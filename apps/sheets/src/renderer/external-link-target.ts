export function externalFileTarget(path: string): string {
  const universal = path.replaceAll('\\', '/')

  const drive = /^[A-Za-z]:/.exec(universal)?.[0]
  const rest = drive === undefined ? universal : universal.slice(drive.length)
  const trimmed = rest.startsWith('/') ? rest.slice(1) : rest
  const encoded = trimmed.split('/').map(encodeURIComponent).join('/')
  return drive === undefined ? `file:///${encoded}` : `file:///${drive}/${encoded}`
}
