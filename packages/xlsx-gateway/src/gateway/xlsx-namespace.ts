const NORMALIZABLE_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://schemas.openxmlformats.org/package/2006/relationships',
  'http://schemas.openxmlformats.org/package/2006/content-types',
])

const SPREADSHEETML_NAMESPACE = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE_RELATIONSHIPS_NAMESPACE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const ROOT_START_TAG = /<(?![?!])(?:[^>"']|"[^"]*"|'[^']*')*?\/?>/

export function ensureRelationshipNamespace(partXml: string): string {
  const root = ROOT_START_TAG.exec(partXml)?.[0]
  if (!root || /\bxmlns:r\s*=/.test(root)) return partXml
  const bound = root.replace(/^<([^\s/>]+)/, `<$1 xmlns:r="${OFFICE_RELATIONSHIPS_NAMESPACE}"`)

  return partXml.replace(root, () => bound)
}

export function normalizeOoxmlPartPrefix(xml: string): string {
  const root = /<(?![?!])([^\s/>]+)((?:[^>"']|"[^"]*"|'[^']*')*?)\/?>/.exec(xml)
  if (!root?.[1]) return xml
  const colon = root[1].indexOf(':')
  if (colon <= 0) return xml
  const prefix = root[1].slice(0, colon)
  if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(prefix)) return xml

  const rootTag = root[0]
  const declarationPattern = new RegExp(`xmlns:${prefix}\\s*=\\s*"([^"]*)"`)
  const declaration = declarationPattern.exec(rootTag)
  const uri = declaration?.[1]
  if (declaration === null || uri === undefined || !NORMALIZABLE_NAMESPACES.has(uri)) return xml

  if (xml.includes('<![CDATA[') || xml.includes('<!--')) return xml

  if (/\sxmlns\s*=\s*["']/.test(xml)) return xml

  for (const other of xml.matchAll(new RegExp(`\\sxmlns:${prefix}\\s*=\\s*"([^"]*)"`, 'g'))) {
    if (other[1] !== uri) return xml
  }

  const stripped = xml.replaceAll(`<${prefix}:`, '<').replaceAll(`</${prefix}:`, '</')

  const bindings = new RegExp(`\\s${prefix}:`).test(stripped)
    ? `xmlns="${uri}" ${declaration[0]}`
    : `xmlns="${uri}"`
  let result = stripped.replace(declaration[0], bindings)

  if (
    uri === SPREADSHEETML_NAMESPACE &&
    !new RegExp(`xmlns:r\\s*=\\s*"`).test(ROOT_START_TAG.exec(result)?.[0] ?? '') &&
    [...result.matchAll(/\sxmlns:r\s*=\s*"([^"]*)"/g)].every(
      (other) => other[1] === OFFICE_RELATIONSHIPS_NAMESPACE,
    )
  ) {
    result = result.replace(
      `xmlns="${uri}"`,
      `xmlns="${uri}" xmlns:r="${OFFICE_RELATIONSHIPS_NAMESPACE}"`,
    )
  }
  return result
}
