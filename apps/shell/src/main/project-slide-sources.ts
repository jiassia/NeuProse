import { createHash } from 'node:crypto'
import { openPptx } from '@neuprose/pptx-engine'
import { readSlideSourceExcerpts } from '@neuprose/pipelines/slides'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

type Material = { path: string; absolutePath: string; version: string; text: string }
export async function checkSlideSources(deck: Buffer, rawBindings: unknown, read: (path: string) => Promise<Material>, publicSources: unknown = []) {
  const bindings = rawBindings ?? []
  if (!Array.isArray(bindings) || bindings.length > 24) throw new RuntimeError('INVALID_ARGUMENT', '最多选择 24 份材料。')
  const files = new Map<string, string>()
  for (const item of bindings) {
    if (!item || typeof item.document !== 'string' || typeof item.path !== 'string' || files.has(item.document))
      throw new RuntimeError('INVALID_ARGUMENT', '请为每个来源名称明确指定一份材料。')
    files.set(item.document, item.path)
  }
  const opened = await openPptx(deck)
  if (opened.deck.slides.length > 200) throw new RuntimeError('PAYLOAD_LIMIT', '每次核对最多 200 页。')
  const materials = new Map<string, Material | null>()
  const aliases = new Map<string, number>()
  if (!Array.isArray(publicSources) || publicSources.length > 24) throw new RuntimeError('INVALID_ARGUMENT', '最多选择 24 个公开 DOI。')
  const publicDois = new Map<string, string>()
  for (const item of publicSources) {
    if (typeof item?.document !== 'string' || typeof item.doi !== 'string' || item.doi.length > 200 ||
        !/^10\.\d{4,9}\/[A-Za-z0-9._;()/:+-]+$/.test(item.doi) || publicDois.has(item.document))
      throw new RuntimeError('INVALID_ARGUMENT', '请输入可公开的 DOI 标识。')
    publicDois.set(item.document, item.doi)
  }
  const pages = []
  const manifest = ['# 汇报来源清单', '', '| 页码 | 来源编号 | 位置 |', '|---|---|---|']
  for (const [index, slide] of opened.deck.slides.entries()) {
    const entries = readSlideSourceExcerpts(slide.originalXml), claims = []
    for (const entry of entries) {
      const path = files.get(entry.document)
      if (path && !materials.has(path)) {
        try { materials.set(path, await read(path)) }
        catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'ENOENT' &&
              !(error instanceof RuntimeError && ['RESOURCE_UNAVAILABLE', 'CAPABILITY_UNSUPPORTED'].includes(error.code))) throw error
          materials.set(path, null)
        }
      }
      const material = path ? materials.get(path) : undefined
      const matches = !!material && material.text.includes(entry.excerpt)
      const sameVersion = !!entry.version && !!material && [material.version, material.version.replace(/^(disk|editor):/, '')]
        .some(version => createHash('sha256').update(version).digest('hex') === entry.version)
      const status = !path ? 'choose-source' : !material ? 'missing' : !matches ? 'needs-review' :
        sameVersion ? 'current' : 'quote-present-recheck-version'
      claims.push({ document: entry.document, excerpt: entry.excerpt, status, ...(material ? { version: material.version } : {}) })
      const alias = aliases.get(entry.document) ?? aliases.size + 1
      aliases.set(entry.document, alias)
      // The public copy discloses only stable local numbering, never private filenames, passages or paths.
      manifest.push('| ' + (index + 1) + ' | ' + alias + ' | ' + (entry.tableRow ? '表格行 ' + entry.tableRow : '原稿摘录') + ' |')
    }
    if (!claims.length) manifest.push('| ' + (index + 1) + ' | — | 待补材料 |')
    pages.push({ page: index + 1, part: slide.path, claims })
  }
  for (const [document, doi] of publicDois) {
    const alias = aliases.get(document)
    if (alias === undefined) throw new RuntimeError('INVALID_ARGUMENT', '演示稿中没有对应的来源编号。')
    manifest.push('', '来源 ' + alias + ' · <https://doi.org/' + doi.split('/').map(encodeURIComponent).join('/') + '>')
  }
  return { pages, manifest: manifest.join('\n') + '\n', sources: [...materials.values()].flatMap(item => item ?
    [{ path: item.path, absolutePath: item.absolutePath, version: item.version }] : []) }
}
