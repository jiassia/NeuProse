export function normalizeBaseUrl(raw: string | undefined, fallback: string): string {
  const candidate = (raw ?? fallback).trim()
  if (candidate === '' || candidate.length > 2048) {
    throw new Error('Base URL must be a non-empty http(s) URL under 2048 characters')
  }
  let parsed: URL
  try {
    parsed = new URL(candidate)
  } catch {
    throw new Error('Base URL must be a valid http(s) URL')
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error('Base URL must use http or https')
  }
  if (parsed.username || parsed.password) {
    throw new Error('Base URL must not embed credentials; put the key in the API key field')
  }
  parsed.hash = ''
  return parsed.toString()
}

export function stripTrailingV1(base: string): string {
  const q = base.indexOf('?')
  const path = (q === -1 ? base : base.slice(0, q)).replace(/\/+$/, '').replace(/\/v1$/, '')
  return q === -1 ? path : `${path}${base.slice(q)}`
}

export function appendPath(base: string, path: string): string {
  const q = base.indexOf('?')
  return q === -1 ? `${base}${path}` : `${base.slice(0, q)}${path}${base.slice(q)}`
}
