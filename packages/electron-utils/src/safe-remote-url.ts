import { lookup } from 'node:dns/promises'
import type { LookupAddress, LookupOptions } from 'node:dns'
import { BlockList, isIP } from 'node:net'
import { Agent, fetch as undiciFetch, getGlobalDispatcher, type Dispatcher } from 'undici'

const blockedAddresses = (() => {
  const list = new BlockList()
  list.addSubnet('0.0.0.0', 8)
  list.addSubnet('10.0.0.0', 8)
  list.addSubnet('100.64.0.0', 10)
  list.addSubnet('127.0.0.0', 8)
  list.addSubnet('169.254.0.0', 16)
  list.addSubnet('172.16.0.0', 12)
  list.addSubnet('192.0.0.0', 24)
  list.addSubnet('192.168.0.0', 16)
  list.addSubnet('198.18.0.0', 15)
  list.addSubnet('224.0.0.0', 4)
  list.addSubnet('240.0.0.0', 4)
  list.addAddress('::', 'ipv6')
  list.addAddress('::1', 'ipv6')
  list.addSubnet('::', 96, 'ipv6')
  list.addSubnet('64:ff9b::', 96, 'ipv6')
  list.addSubnet('fc00::', 7, 'ipv6')
  list.addSubnet('fe80::', 10, 'ipv6')
  list.addSubnet('ff00::', 8, 'ipv6')
  return list
})()

const fakeIpRange = (() => {
  const list = new BlockList()
  list.addSubnet('198.18.0.0', 15)
  return list
})()

export function isFakeIpDnsArtifact(ip: string): boolean {
  return isIP(ip) === 4 && fakeIpRange.check(ip, 'ipv4')
}

export function isBlockedAddress(ip: string): boolean {
  const family = isIP(ip)
  if (family === 0) return true
  return blockedAddresses.check(ip, family === 4 ? 'ipv4' : 'ipv6')
}

const BLOCKED_HOST_SUFFIXES: readonly string[] = ['.localhost', '.local', '.internal']

export interface RemoteTargetAddress {
  address: string
  family: 4 | 6
}

export interface SafeRemoteTarget {

  url: string

  hostname: string
  addresses: RemoteTargetAddress[]

  literal: boolean
}

const normalizeHost = (hostname: string): string =>
  hostname
    .replace(/^\[|\]$/g, '')
    .toLowerCase()
    .replace(/\.+$/, '')

export async function resolveSafeRemoteTarget(raw: unknown): Promise<SafeRemoteTarget | null> {
  if (typeof raw !== 'string') return null
  let url: URL
  try {
    url = new URL(raw)
  } catch {
    return null
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return null

  const host = normalizeHost(url.hostname)
  if (host === '') return null
  const literalFamily = isIP(host)
  if (literalFamily !== 0) {
    if (isBlockedAddress(host)) return null
    return {
      url: url.toString(),
      hostname: host,
      literal: true,
      addresses: [{ address: host, family: literalFamily === 4 ? 4 : 6 }],
    }
  }
  if (host === 'localhost' || BLOCKED_HOST_SUFFIXES.some((s) => host.endsWith(s))) return null
  try {
    const addrs = await lookup(host, { all: true })
    if (
      addrs.length === 0 ||
      !addrs.every((a) => !isBlockedAddress(a.address) || isFakeIpDnsArtifact(a.address))
    ) {
      return null
    }
    return {
      url: url.toString(),
      hostname: host,
      literal: false,
      addresses: addrs.map((a) => ({
        address: a.address,
        family: a.family === 6 ? 6 : 4,
      })),
    }
  } catch {
    return null
  }
}

export async function isSafeRemoteUrl(raw: unknown): Promise<boolean> {
  return (await resolveSafeRemoteTarget(raw)) !== null
}

type PinnedLookup = (
  hostname: string,
  options: LookupOptions,
  callback: (
    err: NodeJS.ErrnoException | null,
    address: string | LookupAddress[],
    family?: number,
  ) => void,
) => void

export function pinnedLookup(target: SafeRemoteTarget): PinnedLookup {
  return (hostname, options, callback) => {
    if (normalizeHost(hostname) !== target.hostname) {
      const err: NodeJS.ErrnoException = new Error(
        `ssrf guard: refusing to connect to unvalidated host ${hostname}`,
      )
      err.code = 'ESSRFHOST'
      callback(err, '')
      return
    }

    if (options.all) {
      callback(null, target.addresses)
      return
    }
    const pick =
      (options.family !== undefined
        ? target.addresses.find((a) => a.family === options.family)
        : undefined) ?? target.addresses[0]
    if (!pick) {

      const err: NodeJS.ErrnoException = new Error('ssrf guard: no validated address to pin')
      err.code = 'ESSRFHOST'
      callback(err, '')
      return
    }
    callback(null, pick.address, pick.family)
  }
}

export interface FetchWithSsrfGuardOptions {

  maxRedirects?: number
  headers?: Record<string, string>

  signal?: AbortSignal

  fetchImpl?: typeof fetch
  allowUrl?: (url: string) => boolean
}

const PROXY_DISPATCHER_SYMBOLS: ReadonlySet<string> = new Set([
  'proxy agent options',
  'proxy client',
  'proxy agent',
  'proxy headers',
  'tunnel proxy',
])

function globalDispatcherRoutesThroughProxy(): boolean {
  const d: unknown = getGlobalDispatcher()
  if (d === null || typeof d !== 'object') return false
  return Object.getOwnPropertySymbols(d).some((s) =>
    PROXY_DISPATCHER_SYMBOLS.has(s.description ?? ''),
  )
}

export async function fetchWithSsrfGuard(
  rawUrl: string,
  options: FetchWithSsrfGuardOptions = {},
): Promise<Response | null> {
  const { maxRedirects = 5, headers, signal, fetchImpl, allowUrl } = options

  const hopBudget = Number.isFinite(maxRedirects)
    ? Math.min(Math.max(0, Math.floor(maxRedirects)), 10)
    : 5
  let current = rawUrl
  for (let hop = 0; hop <= hopBudget; hop++) {
    if (allowUrl && !allowUrl(current)) return null
    const target = await resolveSafeRemoteTarget(current)
    if (!target) return null

    const init: Record<string, unknown> = {
      ...(headers ? { headers } : {}),
      ...(signal ? { signal } : {}),
      redirect: 'manual',
    }
    let dispatcher: Dispatcher | undefined
    if (!target.literal && !globalDispatcherRoutesThroughProxy()) {

      dispatcher = new Agent({ connect: { lookup: pinnedLookup(target) } })
      init.dispatcher = dispatcher
    }
    try {
      const resp =
        fetchImpl !== undefined
          ? await fetchImpl(current, init as RequestInit)
          : ((await undiciFetch(current, init as never)) as unknown as Response)
      if (resp.status < 300 || resp.status >= 400) return resp
      const location = resp.headers.get('location')
      if (!location) return null

      try {
        await resp.body?.cancel()
      } catch {

      }
      try {
        current = new URL(location, current).toString()
      } catch {
        return null
      }
    } finally {

      void dispatcher?.close()
    }
  }
  return null
}
