export interface SuggestFileNameOptions {

  content: string
}

interface NamingApi {
  suggestFileName?: (input: { content: string }) => Promise<{
    ok: boolean
    name?: string
    reason?: string
  }>
}

function api(): NamingApi {
  return (window as unknown as { aiNamingApi?: NamingApi }).aiNamingApi ?? {}
}

export async function suggestFileName(options: SuggestFileNameOptions): Promise<string> {
  const call = api().suggestFileName
  if (!call) return ''

  if (!options.content.trim()) return ''
  try {
    const result = await call({ content: options.content })
    if (!result?.ok) return ''

    return result.name?.trim() ? result.name.trim() : ''
  } catch {
    return ''
  }
}
