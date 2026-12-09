type FetchLike = (url: string, init?: RequestInit) => Promise<Response>

let rescueFetch: FetchLike | null = null

export function setRescueFetch(fn: FetchLike | null): void {
  rescueFetch = fn
}

export const AI_DEFAULT_USER_AGENT = 'Neuprose'

let userAgent = AI_DEFAULT_USER_AGENT

export function setAiUserAgent(ua: string): void {
  userAgent = ua || AI_DEFAULT_USER_AGENT
}

export function withUserAgent(init: RequestInit): RequestInit {
  const given = init.headers
  const headers: Record<string, string> = Object.create(null)
  const spellings = new Map<string, string>()
  const set = (name: string, value: string) => {
    const key = name.toLowerCase()
    const previous = spellings.get(key)
    if (previous !== undefined && previous !== name) delete headers[previous]
    spellings.set(key, name)
    headers[name] = value
  }
  if (given instanceof Headers) given.forEach((value, name) => set(name, value))
  else if (Array.isArray(given)) for (const [name, value] of given) set(name, value)
  else if (given) for (const [name, value] of Object.entries(given)) set(name, value)
  if (!Object.keys(headers).some((name) => name.toLowerCase() === 'user-agent')) {
    headers['User-Agent'] = userAgent
  }
  return { ...init, headers }
}

function isBlockPage(response: Response): boolean {
  return (
    response.status === 403 && (response.headers.get('content-type') || '').includes('text/html')
  )
}

export interface AiFetchOptions {

  allowRescue?: boolean
}

export async function aiFetch(
  url: string,
  rawInit: RequestInit,
  options: AiFetchOptions = {},
): Promise<Response> {
  const init = withUserAgent(rawInit)
  const signal = init.signal as AbortSignal | null | undefined
  // A transport failure does not prove the server did not accept a generation.
  const replaySafe = ['GET', 'HEAD', 'OPTIONS'].includes((init.method ?? 'GET').toUpperCase()) && init.body == null
  let response: Response
  try {
    response = await fetch(url, init)
  } catch (primaryError) {
    if (!replaySafe || !rescueFetch || options.allowRescue === false || signal?.aborted) throw primaryError
    console.warn('[ai-provider] fetch failed, retrying via rescue fetch:', String(primaryError))
    try {
      return await rescueFetch(url, init)
    } catch {
      throw primaryError
    }
  }
  if (
    rescueFetch &&
    options.allowRescue !== false &&
    replaySafe &&
    !signal?.aborted &&
    isBlockPage(response)
  ) {
    console.warn(
      '[ai-provider] 403 block page from',
      new URL(url).host,
      '- retrying via rescue fetch',
    )
    try {
      const rescued = await rescueFetch(url, init)
      if (!isBlockPage(rescued)) {
        await response.body?.cancel().catch(() => undefined)
        return rescued
      }
      await rescued.body?.cancel().catch(() => undefined)
    } catch {
      // fall through to the primary response
    }
  }
  return response
}
