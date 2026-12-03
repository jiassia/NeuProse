import type JSZip from 'jszip'

export async function addDocumentPart(
  zip: JSZip,
  name: string,
  xml: string,
  relType: string,
  contentType: string,
  repeatable = false,
): Promise<string | null> {
  zip.file(`word/${name}`, xml)
  const relsPath = 'word/_rels/document.xml.rels'
  const rels = await zip.file(relsPath)?.async('string')
  let id: string | null = null
  if (rels && (repeatable || !rels.includes(`Type="${relType}"`))) {
    const used = new Set([...rels.matchAll(/Id="(rId\d+)"/g)].map((m) => m[1]))
    let n = used.size + 1
    while (used.has(`rId${n}`)) n++
    id = `rId${n}`
    zip.file(
      relsPath,
      rels.replace(
        '</Relationships>',
        `<Relationship Id="${id}" Type="${relType}" Target="${name}"/></Relationships>`,
      ),
    )
  }
  const typesPath = '[Content_Types].xml'
  const types = await zip.file(typesPath)?.async('string')
  if (types && !types.includes(`PartName="/word/${name}"`)) {
    zip.file(
      typesPath,
      types.replace(
        '</Types>',
        `<Override PartName="/word/${name}" ContentType="${contentType}"/></Types>`,
      ),
    )
  }
  return id
}
