import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { readFile, readdir, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import { it } from 'vitest'
import { pdfToTextPages } from '@neuprose/file-parse'
import { getSlideNotes, openPptx } from '@neuprose/pptx-engine'
import { blankXlsxBuffer } from '@neuprose/xlsx-gateway/gateway/csv-import-xlsx'
import {
  applyCellEditsToXlsx,
  readBasicWorkbook,
} from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import { readPaperCrop } from '../../apps/shell/src/main/presentation-paper-crop'
import { readResearchDataset } from '../../apps/shell/src/main/research-table'
import { inspectResearchWord } from '../../apps/shell/src/main/research-word-source'
import { researchPictureAsset } from '../../apps/slides/src/main/agent-source-assets'
import { estimateNotesSeconds } from '../../packages/pipelines/src/slides/speaking-plan'
import {
  compileSceneNative,
  type ResolvedSceneAsset,
} from '../../packages/pipelines/src/slides/scene-native'
import {
  ledgerHash,
  type Scene,
  type SceneElement,
  type SceneSlide,
  type TrustedLedger,
} from '../../packages/pipelines/src/slides/scene-contract'
import {
  readSlideSourceExcerpts,
  type ResearchLocation,
  type SlideSourceExcerpt,
} from '../../packages/pipelines/src/slides/slide-evidence'

const directory = resolve('apps/shell/resources/demo-research-workspace')
const pdfName = 'paper.pdf'
const wordName = 'manuscript-draft.docx'
const bookName = 'experiment-results.xlsx'
const templateName = 'lab-template.pptx'
const deckName = 'Lab-Meeting-Demo.pptx'
const licenseName = 'LICENSE-DEMO.txt'
const paperHash = 'ed60d4b71c36d650757c7adfe1d52afb5b6b125b7b747f74f79d5ad80e94c017'
const doi = 'https://doi.org/10.1371/journal.pcbi.1005510'
const caption = 'Example of gathering columns to create tidy data.'
const method = '以站点与年份组成复合键，逐一比较重整前后的六个值。'
const tab = 'Fig 1'
const rows = [
  ['site', '1999', '2000'],
  ['Whitehorse', 745, 2666],
  ['Yellowknife', 37737, 80488],
  ['Inuvik', 212258, 213766],
] as const
const font = 'Microsoft YaHei'
const colors = {
  ink: '#18313F',
  teal: '#0D6863',
  muted: '#43606B',
  pale: '#EAF2F1',
  gold: '#F4CB88',
  white: '#FFFFFF',
}
const sha = (data: Uint8Array) => createHash('sha256').update(data).digest('hex')
const read = (name: string) => readFile(join(directory, name))
const put = (name: string, bytes: string | Uint8Array) => writeFile(join(directory, name), bytes)
const license = `NeuProse Lab Meeting Demo

paper.pdf is the publisher's version of:
Wilson G, Bryan J, Cranston K, Kitzes J, Nederbragt L, Teal TK (2017).
Good enough practices in scientific computing. PLOS Computational Biology 13(6): e1005510.
${doi}
Copyright © 2017 Wilson et al. Creative Commons Attribution 4.0 International.
https://creativecommons.org/licenses/by/4.0/
Publisher PDF: https://journals.plos.org/ploscompbiol/article/file?id=10.1371/journal.pcbi.1005510&type=printable
PDF SHA-256: ${paperHash}

Slide 3 crops Figure 1 from physical page 5 at 288 DPI. The figure is reproduced in full and the surrounding page is omitted. The Excel workbook transcribes its six illustrative values, without rounding or unit conversion. The chart and table on slide 4 use that transcription.

The Word note, its illustration and relative-difference check, the lab template, and the slide design are original NeuProse demo materials. The check is an illustration of reproducible data handling based on the paper's example values. The original NeuProse materials follow the repository license.
https://github.com/jiassia/NeuProse/blob/main/LICENSE
`

type Asset = Omit<Scene['assets'][number], 'id'> & { id: string }
type LocalText = {
  role?: 'title' | 'body' | 'source' | 'label'
  color?: string
  bold?: boolean
  align?: 'left' | 'center' | 'right'
  containerId?: string
}

it('builds and reads back the seven-slide research workspace', async () => {
  const [paper, wordBytes, template] = await Promise.all([
    read(pdfName),
    read(wordName),
    read(templateName),
  ])
  assert.equal(paper.length, 2_061_591)
  assert.equal(sha(paper), paperHash)
  const word = await inspectResearchWord(wordName, wordBytes)
  assert.deepEqual(word.warnings, [])
  assert.equal(word.paragraphs.find(({ paragraph }) => paragraph === 2)?.text, method)
  assert.equal(word.figures.length, 1)
  assert.equal(word.equations.length, 1)
  const [figure] = word.figures
  const [equation] = word.equations
  assert.equal(figure!.paragraph, 3)
  assert.equal(figure!.caption, '图 1 按站点和年份逐值核对')
  assert.equal(equation!.paragraph, 5)
  assert.match(equation!.omml, /<m:f>/)

  const workbookRows = [
    ...rows,
    [],
    ['论文图 1 示例值', '物理页码 5'],
    [doi],
    ['© 2017 Wilson 等人。来源图及转录值采用 CC BY 4.0。'],
  ]
  const workbook = await applyCellEditsToXlsx(
    await blankXlsxBuffer(tab),
    workbookRows.flatMap((row, r) =>
      row.map((value, column) => ({
        sheetName: tab,
        row: r,
        column,
        writeValue: true,
        cell: { value },
        style:
          r === 0
            ? { fillColor: colors.teal, fontColor: colors.white, bold: true, fontFamily: font }
            : {
                fontFamily: font,
                fontColor: colors.ink,
                ...(r < 4 && r % 2 === 0 ? { fillColor: colors.pale } : {}),
              },
      })),
    ),
    [
      {
        sheetName: tab,
        ops: [
          { kind: 'set-col-size', start: 0, end: 0, size: 26 },
          { kind: 'set-col-size', start: 1, end: 2, size: 16 },
          { kind: 'set-row-size', start: 0, end: 0, size: 23 },
        ],
      },
    ],
  )
  const dataset = await readResearchDataset(workbook.buffer, bookName, 'A1:C4', tab)
  assert.deepEqual(dataset.data.categories, ['Whitehorse', 'Yellowknife', 'Inuvik'])
  assert.deepEqual(dataset.data.series, [
    { name: '1999', values: [745, 37_737, 212_258] },
    { name: '2000', values: [2666, 80_488, 213_766] },
  ])
  dataset.data.unit = 'cases'
  dataset.data.sourceIds = [pdfName, bookName]

  const { crop, asset: paperAsset } = await readPaperCrop(() => directory, {
    pdfPath: pdfName,
    pageIndex: 4,
    regionLabel: 'Fig 1',
    dpi: 288,
    normalizedBBox: { x: 0.321, y: 0.094, w: 0.6, h: 0.181 },
  })
  assert.equal(crop.sourceSha256, paperHash)
  assert.deepEqual([crop.pixelWidth, crop.pixelHeight], [1469, 573])
  assert.equal(
    paperAsset.sha256,
    'd644e4a2a8b2bdf2b3e1ee673c6b9d26f12079e403e0ffb91175a6766c0e33b3',
  )
  const wordAsset = researchPictureAsset({
    data: figure!.data,
    resourceId: `source-asset:word-${figure!.sha256.slice(0, 40)}`,
    documentKind: 'docs',
    documentId: wordName,
    revision: word.sha256,
    label: figure!.caption,
  })

  const pdf = (page: number, label?: string): ResearchLocation => ({
    sourcePath: pdfName,
    sha256: paperHash,
    anchor: `p. ${page}`,
    ...(label ? { label } : {}),
  })
  const doc = (block: number, label?: string): ResearchLocation => ({
    sourcePath: wordName,
    sha256: word.sha256,
    anchor: `block: ${block}`,
    ...(label ? { label } : {}),
  })
  const locate = (research: ResearchLocation, excerpt: string): SlideSourceExcerpt => ({
    document: research.sourcePath,
    research,
    excerpt,
  })
  const sourceFigure = pdf(5, 'Fig 1')
  const wordFigure = doc(3, figure!.caption)
  const wordEquation = doc(5, '式 1')
  const dataLoc = dataset.research
  const deckId = 'lab-meeting-demo'
  const sources: Scene['sources'] = [
    {
      id: pdfName,
      kind: 'document',
      label: 'Wilson 等人，2017',
      locator: doi,
      snapshotRevision: paperHash,
    },
    {
      id: wordName,
      kind: 'document',
      label: '宽表重整方法稿',
      locator: wordName,
      snapshotRevision: word.sha256,
    },
    {
      id: bookName,
      kind: 'document',
      label: '图 1 数据转录',
      locator: dataLoc.anchor,
      snapshotRevision: dataLoc.sha256,
    },
  ]
  const pdfQuotes = new Map([
    [1, 'Good enough practices in scientific computing'],
    [3, 'Save the raw data.'],
    [5, caption],
    [9, 'Project organization'],
  ])
  for (const [page, quote] of pdfQuotes) {
    const [sourceText] = await pdfToTextPages(paper, 4_000_000, page)
    assert.ok(
      sourceText?.replace(/\s+/g, ' ').includes(quote),
      `${quote} must match physical page ${page}`,
    )
  }
  const paperQuote = (page: number, label?: string) =>
    locate(pdf(page, label), pdfQuotes.get(page)!)
  const methodQuote = locate(doc(2, '复合键'), method)
  const savedAssets: Asset[] = [
    {
      id: 'paper-figure',
      resourceId: paperAsset.resourceId,
      kind: 'source-figure',
      sha256: paperAsset.sha256,
      sourceIds: [pdfName],
      preserveOriginal: true,
    },
    {
      id: 'word-figure',
      resourceId: wordAsset.resourceId,
      kind: 'source-figure',
      sha256: wordAsset.sha256,
      sourceIds: [wordName],
      preserveOriginal: true,
    },
  ]
  const resolved = new Map<string, ResolvedSceneAsset>([
    [
      paperAsset.resourceId,
      {
        bytes: crop.data,
        mime: paperAsset.mime,
        cropSource: paperAsset.cropSource,
        research: sourceFigure,
      },
    ],
    [
      wordAsset.resourceId,
      {
        bytes: figure!.data,
        mime: wordAsset.mime,
        cropSource: wordAsset.cropSource,
        research: wordFigure,
      },
    ],
  ])
  const pageSources: Record<string, SlideSourceExcerpt[]> = {}
  const slides: SceneSlide[] = []
  const claims: Scene['claims'] = []
  const requirements: TrustedLedger['requirements'] = []

  function page(
    title: string,
    purpose: string,
    refs: SlideSourceExcerpt[],
    narration: string,
    question: string,
    cover = false,
  ) {
    const id = `page-${slides.length + 1}`
    const sourceIds = [...new Set(refs.map((ref) => ref.document))]
    const claimId = `${id}-claim`
    const elements: SceneElement[] = []
    const exact = `${id}-lede`
    const base = (
      name: string,
      x: number,
      y: number,
      width: number,
      height: number,
    ): Pick<SceneElement, 'id' | 'box' | 'z' | 'sourceIds' | 'claimIds'> => ({
      id: `${id}-${name}`,
      box: { x, y, width, height },
      z: elements.length + 1,
      sourceIds,
      claimIds: name === 'lede' ? [claimId] : [],
    })
    const text = (
      name: string,
      copy: string,
      x: number,
      y: number,
      w: number,
      h: number,
      size: number,
      opts: LocalText = {},
    ) =>
      elements.push({
        ...base(name, x, y, w, h),
        type: 'text',
        editableKind: 'native-text',
        role: opts.role ?? 'body',
        runs: [{ text: copy, ...(opts.bold ? { bold: true } : {}) }],
        fontFamily: font,
        fontSizePt: size,
        color: opts.color ?? colors.ink,
        align: opts.align ?? 'left',
        paddingPt: 0,
        ...(opts.containerId ? { containerId: `${id}-${opts.containerId}` } : {}),
      })
    const shape = (name: string, x: number, y: number, w: number, h: number, fill: string) =>
      elements.push({
        ...base(name, x, y, w, h),
        type: 'shape',
        editableKind: 'native-shape',
        role: 'decoration',
        shape: 'rect',
        fill,
      })
    const image = (
      name: string,
      assetRef: string,
      alt: string,
      x: number,
      y: number,
      w: number,
      h: number,
    ) => {
      elements.push({
        ...base(name, x, y, w, h),
        claimIds: [claimId],
        type: 'image',
        role: 'evidence',
        editableKind: 'editable-image',
        assetRef,
        alt,
        fit: 'contain',
      })
      requirements.push({
        id: `${id}-${name}-required`,
        kind: 'source-image',
        slideId: id,
        elementId: `${id}-${name}`,
        claimId,
        assetRef,
      })
    }
    pageSources[id] = refs
    const answer = refs[0]!
    const { sha256, anchor } = answer.research!
    slides.push({
      id,
      title,
      purpose,
      sourceIds,
      claimIds: [claimId],
      elements,
      notes: {
        text: narration,
        sourceIds,
        academic: {
          locale: 'zh',
          questions: [{ question, answer: answer.excerpt, source: { sha256, anchor } }],
        },
      },
    })
    claims.push({ id: claimId, text: purpose, required: true, sourceIds })
    requirements.push({
      id: `${id}-claim-required`,
      kind: 'exact-text',
      slideId: id,
      elementId: exact,
      claimId,
      expectedText: purpose,
      minFontPt: 17,
    })
    if (!cover) {
      text('title', title, 48, 45, 864, 52, 34, { role: 'title', bold: true })
      text('lede', purpose, 48, 103, 864, 37, 19, { color: colors.muted })
      shape('rule', 48, 151, 864, 1, colors.teal)
    }
    return { id, text, shape, image, base, elements, claimId }
  }

  {
    const title = '一份别人能重跑的研究'
    const purpose = '从原始数据出发，保留每一步的证据。'
    const p = page(
      title,
      purpose,
      [paperQuote(1)],
      '这篇文章面向刚开始用计算做科研的人。作者建议把计算过程当作实验流程来记录。本次从论文的一张图出发，演示怎样保留输入、记录重整步骤，并回到原始数值。',
      '这份实践指南的原始题名是什么？',
      true,
    )
    p.shape('cover-band', 48, 72, 864, 296, colors.ink)
    p.shape('cover-line', 72, 108, 84, 3, colors.gold)
    p.text('title', title, 72, 137, 770, 80, 53, {
      role: 'title',
      bold: true,
      color: colors.white,
      containerId: 'cover-band',
    })
    p.text('lede', purpose, 72, 228, 754, 44, 24, {
      color: colors.white,
      containerId: 'cover-band',
    })
    p.text(
      'publication',
      'Wilson 等人　/　PLOS Computational Biology　/　2017',
      72,
      303,
      748,
      36,
      19,
      { color: colors.gold, containerId: 'cover-band' },
    )
    p.text('citation', 'Good enough practices in scientific computing', 48, 391, 864, 36, 19, {
      role: 'source',
    })
    p.text('doi', doi, 48, 430, 864, 26, 15, { role: 'source', color: colors.muted })
  }
  {
    const p = page(
      '先保存原始数据',
      '每次转换都从可核对的原始记录出发。',
      [paperQuote(3), paperQuote(5)],
      '保存原始数据意味着后续步骤有一个可核对的起点。作者还建议备份原始文件，用脚本保存每次改动，并整理成可供分析的数据。这些做法让同事和几个月后的自己能回答同一个问题：这个值怎么来的？',
      '论文对原始数据的第一条建议是什么？',
    )
    const steps = [
      ['原始记录', '保存来源文件和备份'],
      ['转换脚本', '记录清理、重整和筛选'],
      ['分析输入', '保留字段含义和来源'],
    ]
    steps.forEach(([title, detail], index) => {
      const x = 48 + index * 299
      p.shape(`step-${index}`, x, 201, 266, 151, index === 1 ? colors.ink : colors.pale)
      p.text(`step-title-${index}`, title!, x + 18, 222, 230, 43, 28, {
        bold: true,
        color: index === 1 ? colors.white : colors.ink,
        containerId: `step-${index}`,
      })
      p.text(`step-detail-${index}`, detail!, x + 18, 284, 230, 37, 17, {
        color: index === 1 ? colors.gold : colors.muted,
        containerId: `step-${index}`,
      })
      if (index < 2)
        p.text(`arrow-${index}`, '›', x + 268, 247, 30, 41, 33, {
          color: colors.teal,
          align: 'center',
        })
    })
    p.text('source', '来源　Wilson 等人（2017）Box 1，原文第 3 页', 48, 470, 864, 24, 13, {
      role: 'source',
      color: colors.muted,
    })
  }
  {
    const p = page(
      '把年份从列名移到单元格',
      '论文图 1 展示如何让每行对应一次站点—年份观察。',
      [paperQuote(5, 'Fig 1')],
      '左边的宽表适合眼睛扫读，右边的长表给每个值一行。左表的站点不变，列名中的年份进入 year 字段，原单元格的内容进入 cases。两侧都是论文图一，图内的数值和字段标签保持原样。',
      '图 1 的原文标题如何描述这个例子？',
    )
    p.image(
      'figure',
      'paper-figure',
      'Wilson 等人（2017）图 1，左侧宽表与右侧长表',
      60,
      164,
      840,
      308,
    )
    p.text(
      'source',
      '原图裁切　Wilson 等人（2017）图 1，物理第 5 页　/　CC BY 4.0',
      48,
      478,
      864,
      23,
      13,
      { role: 'source', color: colors.muted },
    )
  }
  {
    const p = page(
      '六个示例值逐一对应',
      '把图中单元格录入工作簿，再将同一选区用于图表与表格。',
      [paperQuote(5, 'Fig 1'), locate(dataLoc, rows.map((row) => row.join(' / ')).join('\n'))],
      '柱图显示两个年份在三个站点的论文示例值，右侧保留细小柱子对应的精确数字。工作簿的三行与两列可逐格对照原图。这里确认的是数值抄录与表达一致，原文使用这组数值说明数据格式。',
      '这组六个示例值出现在哪幅图所描述的操作中？',
    )
    p.elements.push({
      ...p.base('chart', 48, 167, 554, 295),
      claimIds: [p.claimId],
      type: 'chart',
      editableKind: 'native-chart',
      role: 'evidence',
      chartType: 'column',
      dataRef: dataset.data.id,
      showLegend: true,
      valueAxisMin: 0,
      valueAxisTitle: 'cases',
      fontSizePt: 15,
      fontFamily: 'Arial',
    })
    requirements.push({
      id: `${p.id}-chart-required`,
      kind: 'chart-data',
      slideId: p.id,
      elementId: `${p.id}-chart`,
      claimId: p.claimId,
      dataRef: dataset.data.id,
    })
    p.text('table-label', '论文图 1 数据转录', 630, 185, 282, 31, 19, { role: 'label', bold: true })
    p.elements.push({
      ...p.base('native-table', 630, 229, 282, 166),
      type: 'table',
      role: 'evidence',
      editableKind: 'native-table',
      rows: rows.map((row) => row.map(String)),
      headerRows: 1,
      columnWidthsPt: [110, 86, 86],
      fontSizePt: 15,
      verticalAlign: 'middle',
      color: colors.ink,
      fill: colors.pale,
      headerFill: colors.teal,
      headerColor: colors.white,
      borderColor: colors.white,
      borderWidthPt: 1,
    })
    p.text(
      'source',
      '来源　Wilson 等人（2017）图 1；experiment-results.xlsx · Fig 1!A1:C4',
      48,
      478,
      864,
      23,
      13,
      { role: 'source', color: colors.muted },
    )
  }
  {
    const p = page(
      '按站点和年份复核每个值',
      method,
      [
        methodQuote,
        locate(wordFigure, figure!.caption!),
        locate(wordEquation, ''),
        paperQuote(5, 'Fig 1'),
      ],
      '这页的方法稿由 NeuProse 为演示编写。先用站点与年份定位重整前后同一条观察，再比较两个数值。共有六个键，例子中的六个值都相等。分式用来描述单个非零原值的相对差异，原值为零时用逐值比较。',
      '方法稿采用什么键比较重整前后的值？',
    )
    p.image('figure', 'word-figure', figure!.caption!, 48, 182, 548, 231)
    p.text('caption', figure!.caption!, 48, 424, 548, 28, 15, { color: colors.muted })
    p.shape('formula-card', 625, 182, 287, 248, colors.pale)
    p.text('formula-label', '本演示的相对差异', 646, 201, 248, 36, 21, {
      role: 'label',
      bold: true,
      containerId: 'formula-card',
    })
    p.elements.push({
      ...p.base('equation', 648, 253, 241, 91),
      type: 'equation',
      editableKind: 'native-equation',
      role: 'evidence',
      latex: '',
      fontSizePt: 37,
      color: colors.ink,
    })
    p.text('formula-foot', 'N 为同键原值，N′ 为重整后值。', 646, 367, 250, 37, 14, {
      color: colors.muted,
      containerId: 'formula-card',
    })
    p.text('source', '来源　演示方法稿的核对段落、原创示意图与式 1', 48, 478, 864, 23, 13, {
      role: 'source',
      color: colors.muted,
    })
  }
  {
    const p = page(
      '把输入、脚本和结果分开存放',
      '用项目目录回答三个问题：原始数据在哪里、怎么处理、产生了什么。',
      [paperQuote(9)],
      '作者建议把一个研究项目的数字资源放在同一目录，并用容易识别的文件名区分原材料、处理代码与产物。这里画的是根据文章建议整理的通用示意。为目录加上简短说明，再记录可复跑的命令或脚本顺序。',
      '论文把项目文件结构归在哪个章节？',
    )
    p.shape('directory-panel', 48, 188, 378, 245, colors.ink)
    p.text('directory-title', 'research-project/', 74, 210, 330, 33, 22, {
      color: colors.gold,
      bold: true,
      containerId: 'directory-panel',
    })
    const folders = [
      ['data/', '原始记录和字段说明'],
      ['src/', '清理和分析脚本'],
      ['results/', '可复查的图表和输出'],
    ]
    folders.forEach(([name, explanation], index) => {
      const y = 269 + index * 45
      p.text(`dir-${index}`, name!, 74, y, 320, 32, 19, {
        color: colors.white,
        containerId: 'directory-panel',
      })
      p.text(`desc-${index}`, explanation!, 472, y, 422, 32, 23, { bold: true })
    })
    p.text(
      'source',
      '整理自　Wilson 等人（2017）Project organization，原文第 9 页',
      48,
      478,
      864,
      23,
      13,
      { role: 'source', color: colors.muted },
    )
  }
  {
    const p = page(
      '把三件事交给下一位复查者',
      '保留原始数据、写清变换步骤，并让每个结果回到它的来源。',
      [methodQuote, paperQuote(3)],
      '可以从这三个动作开始：保存原始记录，留下处理过程，对照原图与可编辑图表。组会讨论时可以问，六个值相等之外，还能怎样排除漏项或重复？在本演示中应回到方法稿，检查站点与年份组成的键是否唯一，并核对键的集合。',
      '原稿中哪一句话给出了排查漏项和重复的基本做法？',
    )
    p.shape('closing-band', 48, 187, 864, 208, colors.ink)
    p.text('question', '总数相同，怎样发现漏项或重复？', 72, 209, 810, 59, 36, {
      bold: true,
      color: colors.white,
      containerId: 'closing-band',
    })
    p.text('answer', '逐键确认记录的唯一性，再对照重整前后的键集合。', 72, 303, 810, 45, 24, {
      color: colors.gold,
      containerId: 'closing-band',
    })
    p.text(
      'source',
      'Wilson 等人（2017）　/　doi:10.1371/journal.pcbi.1005510　/　CC BY 4.0',
      48,
      478,
      864,
      23,
      13,
      { role: 'source', color: colors.muted },
    )
  }

  const ledger: TrustedLedger = {
    schemaVersion: '1.0',
    ledgerId: `${deckId}-ledger`,
    revision: 1,
    sourceStatus: 'source-grounded',
    sources,
    claims,
    datasets: [dataset.data],
    slideOrder: slides.map(({ id }) => id),
    requirements,
  }
  const scene: Scene = {
    schemaVersion: '2.0',
    deckId,
    title: slides[0]!.title,
    mode: 'native',
    canvas: { width: 960, height: 540, unit: 'pt' },
    tokens: {
      background: colors.white,
      foreground: colors.ink,
      accent: colors.teal,
      fontFamily: font,
      fallbackFonts: ['Arial'],
      titlePt: 34,
      bodyPt: 19,
      sourcePt: 13,
      marginPt: 48,
    },
    sources,
    claims,
    assets: savedAssets,
    datasets: ledger.datasets,
    slides,
    ledgerRef: { id: ledger.ledgerId, revision: ledger.revision, sha256: ledgerHash(ledger) },
  }
  const compiled = await compileSceneNative(scene, ledger, {
    templateBytes: template,
    pageSources,
    academicNotes: true,
    resolveAsset: async (id) => {
      const asset = resolved.get(id)
      assert.ok(asset, id)
      return asset
    },
    resolveDatasetSource: (id) => (id === dataset.data.id ? dataLoc : undefined),
    resolveWordEquation: (slideId, elementId) =>
      slideId === 'page-5' && elementId === 'page-5-equation'
        ? { omml: equation!.omml, research: wordEquation }
        : undefined,
  })
  const deck = await openPptx(compiled.bytes)
  const master = await openPptx(template)
  assert.equal(deck.deck.slides.length, 7)
  const packageParts = [...deck.archive.entries.entries()]
  const preserved = [...master.archive.entries.entries()].filter(([path]) =>
    /^ppt\/(slideMasters|slideLayouts|theme)\//.test(path),
  )
  assert.ok(preserved.length > 0)
  for (const [name, bytes] of preserved)
    assert.deepEqual(deck.archive.entries.get(name), bytes, name)
  for (const asset of savedAssets)
    assert.ok(
      packageParts.some(
        ([name, bytes]) => name.startsWith('ppt/media/') && sha(bytes) === asset.sha256,
      ),
    )
  const workbookParts = packageParts.filter(([path]) => /^ppt\/embeddings\/.*\.xlsx$/.test(path))
  assert.equal(workbookParts.length, 1)
  const chartWorkbook = await readBasicWorkbook(Buffer.from(workbookParts[0]![1]))
  const cells = chartWorkbook.snapshot.sheets[0]!.cells
  const chartRows = [['', '1999', '2000'], ...rows.slice(1)]
  assert.deepEqual(
    chartRows.map((row, i) => row.map((_, col) => cells[`${'ABC'[col]}${i + 1}`]?.value)),
    chartRows.map((row) => [...row]),
  )
  assert.equal(
    deck.deck.slides[3]!.elements.filter(({ type }) => type === 'chart' || type === 'table').length,
    2,
  )
  const mathOf = (xml: string) => /<m:oMath(?:\s[^>]*)?>([\s\S]+?)<\/m:oMath>/.exec(xml)?.[1]
  assert.equal(mathOf(deck.deck.slides[4]!.originalXml), mathOf(equation!.omml))
  const anchored = deck.deck.slides.map((slide, i) => {
    const found = readSlideSourceExcerpts(slide.originalXml)
    const notes = getSlideNotes(deck.archive, slide.path)
    assert.ok(
      notes.includes(slides[i]!.notes.text) &&
        notes.includes('预计讲述时长') &&
        notes.includes('问题 1'),
    )
    for (const ref of pageSources[slides[i]!.id]!) {
      const expected = ref.research!
      assert.ok(
        found.some(
          ({ research }) =>
            research?.sourcePath === expected.sourcePath &&
            research.sha256 === expected.sha256 &&
            research.anchor === expected.anchor,
        ),
        `${i + 1}: ${expected.anchor}`,
      )
    }
    return {
      slide: i + 1,
      seconds: estimateNotesSeconds(notes),
      sources: found.flatMap(({ research }) =>
        research ? [{ path: research.sourcePath, anchor: research.anchor }] : [],
      ),
    }
  })
  await Promise.all([
    put(bookName, workbook.buffer),
    put(deckName, compiled.bytes),
    put(licenseName, license),
  ])
  const files = [pdfName, wordName, bookName, templateName, deckName, licenseName].sort()
  assert.deepEqual((await readdir(directory)).sort(), files)
  const checked = await Promise.all(
    files.map(async (file) => {
      const bytes = await read(file)
      return { file, bytes: bytes.length, sha256: sha(bytes) }
    }),
  )
  assert.ok(checked.reduce((total, item) => total + item.bytes, 0) <= 8_000_000)
  console.log(
    JSON.stringify(
      {
        files: checked,
        preservedTemplateParts: preserved.length,
        figure: {
          page: 5,
          dpi: crop.dpi,
          width: crop.pixelWidth,
          height: crop.pixelHeight,
          sha256: paperAsset.sha256,
        },
        slides: anchored,
      },
      null,
      2,
    ),
  )
})
