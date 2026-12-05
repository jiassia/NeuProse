import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { delimiter, extname, isAbsolute, join } from 'node:path'
import JSZip from 'jszip'
import { assertZipInflatesWithinLimits } from '@neuprose/docx-engine'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

const formats: Record<string, string> = { '.md': 'markdown', '.markdown': 'markdown', '.tex': 'latex', '.docx': 'docx' }
const kinds = ['Note', 'Math', 'Table', 'Cite', 'Image', 'Link', 'RawBlock', 'RawInline'] as const
const names = ['脚注', '数学公式', '表格', '引文', '图片', '链接', '原样块', '原样片段']
type Node = { t: string; c?: unknown }
type Ast = { blocks: Node[]; meta: Record<string, unknown>; 'pandoc-api-version': number[] }

function converter() {
  const name = process.platform === 'win32' ? 'pandoc.exe' : 'pandoc'
  const locations = [process.env.NEUPROSE_PANDOC,
    ...(process.platform === 'win32' ? [process.env.LOCALAPPDATA, process.env.ProgramFiles].filter((p): p is string => !!p).map(p => join(p, 'Pandoc', name)) : []),
    ...(process.env.PATH ?? '').split(delimiter).filter(p => isAbsolute(p)).map(p => join(p, name))]
  const executable = locations.find(p => p && isAbsolute(p) && existsSync(p))
  if (!executable) throw new RuntimeError('CAPABILITY_UNSUPPORTED', '跨格式接续需要本机 Pandoc 3.x。安装后重新打开 NeuProse，或通过 NEUPROSE_PANDOC 指定程序。')
  return executable
}

function run(executable: string, from: string, to: string, data: Buffer, signal: AbortSignal, warnings: Set<string>, standalone = false): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const args = ['--sandbox', '--wrap=none', '-f', from, '-t', to, '-o', '-', ...(standalone ? ['--standalone'] : []), '+RTS', '-M512M', '-RTS']
    const proc = execFile(executable, args, { cwd: tmpdir(), windowsHide: true, encoding: 'buffer', signal, timeout: 45_000, maxBuffer: 20_000_000 }, (error, out, err) => {
      if (error) reject(new RuntimeError(signal.aborted ? 'TASK_STOPPING' : 'CAPABILITY_UNSUPPORTED', err.toString().slice(0, 1000) || error.message))
      else {
        for (const line of err.toString('utf8').split(/\r?\n/)) {
          if (line.trim() && warnings.size < 40) warnings.add(line.trim().slice(0, 500))
        }
        resolve(out)
      }
    })
    proc.stdin?.on('error', error => { if ((error as NodeJS.ErrnoException).code !== 'EPIPE') reject(error) })
    proc.stdin?.end(data)
  })
}

function inventory(ast: Ast) {
  const counts: Record<string, number> = Object.fromEntries(kinds.map(key => [key, 0]))
  const raw: string[] = []
  function walk(value: unknown) {
    if (Array.isArray(value)) { value.forEach(walk); return }
    if (!value || typeof value !== 'object') return
    const node = value as Node
    if (Object.hasOwn(counts, node.t)) counts[node.t]++
    if ((node.t === 'RawBlock' || node.t === 'RawInline') && Array.isArray(node.c)) raw.push(String(node.c[1]))
    Object.values(value).forEach(walk)
  }
  walk(ast.blocks)
  return { counts, raw }
}

export async function convertProjectCopy(bytes: Buffer, path: string, output: string, version: string, signal: AbortSignal) {
  const from = formats[extname(path).toLowerCase()], to = formats[extname(output).toLowerCase()]
  if (!from || !to || from === to) throw new RuntimeError('INVALID_ARGUMENT', '请选择两种不同的稿件格式（Word、Markdown 或 LaTeX）。')
  if (bytes.length > 10_000_000) throw new RuntimeError('PAYLOAD_LIMIT', '单稿转换上限为 10 MB。')
  const executable = converter()
  const warnings = new Set<string>()
  const astOf = async (data: Buffer, format: string): Promise<Ast> => JSON.parse((await run(executable, format, 'json', data, signal, warnings)).toString('utf8'))
  const needsReview: string[] = []
  if (from === 'docx') {
    await assertZipInflatesWithinLimits(bytes, { maxParts: 4000, maxPartBytes: 32_000_000, maxTotalBytes: 160_000_000 })
    const archive = await JSZip.loadAsync(bytes)
    const parts = Object.keys(archive.files).filter(name => /^word\/(?:comments|footnotes|endnotes|header|footer|charts\/|media\/|embeddings\/|vbaProject)/i.test(name) && !archive.files[name]?.dir)
    if (parts.length) needsReview.push('原稿中的独立部件，请核对格式和内容：' + parts.join('、'))
    const doc = await archive.file('word/document.xml')?.async('string')
    if (!doc) throw new RuntimeError('INVALID_ARGUMENT', '缺少 Word 文档正文。')
    for (const [label, re] of [['域', /<w:(?:instrText|fldSimple)\b/g], ['修订', /<w:(?:ins|del)\b/g],
      ['文本框', /<w:txbxContent\b/g], ['分节', /<w:sectPr\b/g]] as const) {
      const count = doc.match(re)?.length ?? 0
      if (count) needsReview.push(label + ' · ' + count)
    }
  }
  const input = await astOf(bytes, from)
  const before = inventory(input)
  // Direct conversion retains the DOCX reader's embedded media during the write.
  const draft = await run(executable, from, to, bytes, signal, warnings, to === 'latex')
  const afterAst = await astOf(draft, to)
  const after = inventory(afterAst)
  for (const key of kinds) if (before.counts[key] !== after.counts[key]) needsReview.push(names[kinds.indexOf(key)] + ' · ' + before.counts[key] + ' → ' + after.counts[key])
  if (before.counts.Image) needsReview.push('请核对图片文件和相对路径；源文件始终保留。')
  needsReview.push(...[...warnings].map(warning => '转换器提示：' + warning))
  const lines = ['原稿：' + path, '原稿版本：' + version, ...kinds.map((key, index) =>
    names[index] + ' · ' + before.counts[key] + ' → ' + after.counts[key]), ...needsReview]
  // Add the report to the output itself so committing one file is sufficient.
  const appendix: Node[] = [{ t: 'Header', c: [2, ['', [], []], [{ t: 'Str', c: '格式迁移核对' }]] },
    ...lines.map(line => ({ t: 'Para', c: [{ t: 'Str', c: line }] })),
    ...before.raw.filter(value => !after.raw.includes(value)).map(value => ({ t: 'CodeBlock', c: [['', [], []], value] }))]
  afterAst.blocks.push(...appendix)
  // Rewriting DOCX via JSON can detach embedded pictures. Text inputs with external
  // images already require separate resource verification in the returned report.
  const result = await run(executable, 'json', to, Buffer.from(JSON.stringify(afterAst)), signal, warnings, to === 'latex')
  const final = await astOf(result, to)
  const header = final.blocks.map(node => node.t === 'Header' && JSON.stringify(node.c).includes('格式迁移核对')).lastIndexOf(true)
  const finalCounts = inventory({ ...final, blocks: final.blocks.slice(0, header) }).counts
  if (header < 0 || kinds.some(key => finalCounts[key] !== after.counts[key]))
    throw new RuntimeError('CONFLICT', '添加核对报告后对象数量发生变化，请保留源格式。')
  return { bytes: result, before: before.counts, after: finalCounts, needsReview }
}
