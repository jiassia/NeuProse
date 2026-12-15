import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import {
  openPptx,
  readTemplateGeometry,
  standaloneWordEquation,
  matchesElementRef,
  type OpenedPptx,
  type Slide,
  type ChartElement,
} from '@neuprose/pptx-engine'
import { formatAddress } from '@neuprose/xlsx-gateway/domain/cell-address'
import { readBasicWorkbook } from '@neuprose/xlsx-gateway/gateway/xlsx-gateway'
import {
  compileSceneNative,
  containsResearchQuote,
  ledgerHash,
  readResearchLocation,
  SceneCompileError,
  type ResearchLocation,
  type Scene,
  type SceneAsset,
  type SceneBox,
  type SceneDataset,
  type SceneElement,
  type SceneSlide,
  type SlideSourceExcerpt,
  type TrustedLedger,
} from '@neuprose/pipelines/slides'
import { normalizeResearchText, type ResearchEvidence } from './research-sources'
import { CliError, EXIT } from './result'

type Section = 'overview' | 'question' | 'method' | 'results' | 'discussion' | 'other'
export const RESEARCH_SCENARIOS = [
  'lab-meeting',
  'thesis-defense',
  'conference',
  'proposal',
  'grant',
] as const
export const RESEARCH_LANGS = ['auto', 'zh', 'en'] as const
export type ResearchScenario = (typeof RESEARCH_SCENARIOS)[number]
export type ResearchLanguage = (typeof RESEARCH_LANGS)[number]
type Locale = Exclude<ResearchLanguage, 'auto'>

const scenarios = {
  'lab-meeting': {
    en: 'Lab meeting',
    zh: '组会汇报',
    order: ['overview', 'results', 'method', 'discussion', 'question', 'other'],
  },
  'thesis-defense': {
    en: 'Thesis defense',
    zh: '论文答辩',
    order: ['question', 'overview', 'method', 'results', 'discussion', 'other'],
  },
  conference: {
    en: 'Conference talk',
    zh: '学术会议报告',
    order: ['overview', 'question', 'results', 'method', 'discussion', 'other'],
  },
  proposal: {
    en: 'Research proposal',
    zh: '开题报告',
    order: ['question', 'method', 'overview', 'discussion', 'results', 'other'],
  },
  grant: {
    en: 'Grant presentation',
    zh: '基金申请汇报',
    order: ['question', 'overview', 'method', 'discussion', 'results', 'other'],
  },
} satisfies Record<ResearchScenario, { en: string; zh: string; order: Section[] }>

const strings = {
  en: {
    deck: 'Research materials',
    author: 'Main manuscript',
    reference: 'Reference material',
    image: 'Source figure',
    equation: 'Source equation',
    chart: 'Source data',
    table: 'Source table',
    source: 'Source',
    overview: 'Overview',
    question: 'Research question',
    method: 'Methods',
    results: 'Results',
    discussion: 'Discussion',
    other: 'Source excerpt',
  },
  zh: {
    deck: '科研资料',
    author: '主稿',
    reference: '参考资料',
    image: '来源原图',
    equation: '来源公式',
    chart: '来源数据',
    table: '来源表格',
    source: '来源',
    overview: '研究概述',
    question: '研究问题',
    method: '研究方法',
    results: '研究结果',
    discussion: '讨论',
    other: '来源摘录',
  },
} as const

type Passage = ResearchEvidence['passages'][number] & { research: ResearchLocation }
type Image = ResearchEvidence['images'][number]
type Equation = ResearchEvidence['equations'][number]
type Dataset = ResearchEvidence['datasets'][number]
type PageContent =
  | { kind: 'passages'; passages: Passage[]; section: Section }
  | { kind: 'image'; asset: Image }
  | { kind: 'equation'; equation: Equation }
  | { kind: 'chart'; dataset: Dataset; categoryTitle?: string }
  | { kind: 'table'; rows: string[][]; panel?: string }

interface ResearchPage {
  location: ResearchLocation
  role: ResearchEvidence['input']['role']
  content: PageContent
  title?: string
  passages: Passage[]
}

function sha256(bytes: Uint8Array | string): string {
  return createHash('sha256').update(bytes).digest('hex')
}

function headingSection(heading: string | undefined): Section {
  const text = heading?.trim().replace(/^[\d.\s]+/u, '') ?? ''
  if (
    /^(?:research questions?|aims?|objectives?|introduction|motivation|background|significance)\b|^(?:研究问题|研究目标|研究背景|引言|绪论|研究意义)/iu.test(
      text,
    )
  )
    return 'question'
  if (/^(?:abstract|summary|overview|highlights)\b|^(?:摘要|概述)/iu.test(text)) return 'overview'
  if (
    /^(?:materials and methods|methods?|methodology|approach|experimental design)\b|^(?:研究方法|材料与方法|方法|实验设计|技术路线)/iu.test(
      text,
    )
  )
    return 'method'
  if (/^(?:results?|findings?|evaluation)\b|^(?:结果|实证结果|研究发现)/iu.test(text))
    return 'results'
  if (
    /^(?:discussion|limitations?|conclusions?|future work)\b|^(?:讨论|局限|结论|展望)/iu.test(text)
  )
    return 'discussion'
  return 'other'
}

function quoteAtMost(text: string, limit: number): string {
  const clean = text.trim()
  if (clean.length <= limit) return clean
  const prefix = clean.slice(0, limit + 1)
  const stops = [...prefix.matchAll(/[。！？；]|[.!?;](?=\s)|\s+/gu)]
  for (const match of stops.reverse()) {
    const end = match.index! + (match[0].trim() ? match[0].length : 0)
    const candidate = clean.slice(0, end).trimEnd()
    if (candidate && containsResearchQuote(clean, candidate)) return candidate
  }
  // A CJK passage can have no spaces or sentence punctuation; retain the exact characters.
  const candidate = Array.from(clean).slice(0, limit).join('')
  return containsResearchQuote(clean, candidate) ? candidate : ''
}

function passagesFor(source: ResearchEvidence): Passage[] {
  const passages: Passage[] = []
  const seen = new Set<string>()
  for (const entry of source.passages) {
    const research = readResearchLocation(entry.research)
    const excerpt = normalizeResearchText(entry.excerpt)
    if (!research || !excerpt || seen.has(excerpt)) continue
    if (research.sourcePath !== source.input.file || research.sha256 !== source.sourceSha256)
      continue
    passages.push({ ...entry, excerpt, research })
    seen.add(excerpt)
  }
  return passages
}

function assetPages(
  source: ResearchEvidence,
  passages: Passage[],
  warnings: string[],
): ResearchPage[] {
  const { input, sourceSha256 } = source
  const pages: ResearchPage[] = []
  const add = (location: ResearchLocation, content: PageContent, title?: string) => {
    if (
      !readResearchLocation(location) ||
      location.sourcePath !== input.file ||
      location.sha256 !== sourceSha256
    ) {
      throw new CliError(
        EXIT.conversion,
        `An extracted asset cannot be bound to its source: ${input.file}`,
      )
    }
    const related = passages.filter((p) => p.research.anchor === location.anchor).slice(0, 2)
    pages.push({
      location,
      role: input.role,
      content,
      ...(title ? { title } : {}),
      passages: related,
    })
  }
  for (const asset of source.images) add(asset.research, { kind: 'image', asset }, asset.caption)
  for (const equation of source.equations) add(equation.research, { kind: 'equation', equation })
  const paginateTable = (
    research: ResearchLocation,
    headers: string[],
    rows: string[][],
    title?: string,
  ) => {
    const rowCount = Math.max(1, rows.length)
    for (let col = 0; col < headers.length; col += 7) {
      for (let row = 0; row < rowCount; row += 7) {
        const r = rows.slice(row, row + 7).map((cells) => cells.slice(col, col + 7))
        const panel =
          rowCount > 7 || headers.length > 7
            ? `R${row + 1}–${Math.min(row + 7, rowCount)} / C${col + 1}–${Math.min(col + 7, headers.length)}`
            : undefined
        add(
          research,
          { kind: 'table', rows: [headers.slice(col, col + 7), ...r], ...(panel ? { panel } : {}) },
          title,
        )
      }
    }
  }
  const displayedAsDataset = new Set<ResearchLocation>()
  for (const dataset of source.datasets) {
    const { data, research } = dataset
    // Grid sources expose both representations with the same verified binding.
    const grid = source.tables.find((table) => table.research === research)
    if (grid) displayedAsDataset.add(research)
    if (
      data.series.some((series) => series.xValues || series.values.includes(null)) ||
      data.categories.length > 24 ||
      data.series.length > 8
    ) {
      const hasX = data.series.some((series) => series.xValues)
      const headers = [
        grid?.headers[0] ?? '',
        ...data.series.flatMap((series) =>
          series.xValues ? [series.name + ' (x)', series.name] : [series.name],
        ),
      ]
      const rows = data.categories.map((category, i) => [
        category,
        ...data.series.flatMap((series) => [
          ...(series.xValues ? [series.xValues[i] == null ? '' : String(series.xValues[i])] : []),
          series.values[i] == null ? '' : String(series.values[i]),
        ]),
      ])
      paginateTable(research, headers, rows, grid?.caption)
      warnings.push(
        `${input.file} · ${research.anchor}: kept as editable tables to preserve ${hasX ? 'independent x coordinates' : 'blank cells or densely spaced values'}.`,
      )
    } else {
      add(research, { kind: 'chart', dataset, categoryTitle: grid?.headers[0] }, grid?.caption)
    }
  }
  for (const { research, headers, rows, caption } of source.tables) {
    if (!displayedAsDataset.has(research)) paginateTable(research, headers, rows, caption)
  }
  return pages
}

function choosePages(
  evidence: readonly ResearchEvidence[],
  scenario: ResearchScenario,
  warnings: string[],
): ResearchPage[] {
  const order: Section[] = scenarios[scenario].order
  const organized = [...evidence].sort(
    (a, b) => Number(b.input.role === 'author') - Number(a.input.role === 'author'),
  )
  const pages: ResearchPage[] = []
  for (const item of organized) {
    const before = pages.length
    const passages = passagesFor(item)
    const sections = new Map<string, Passage[]>()
    for (const passage of passages) {
      const key = /\.pdf$/iu.test(item.input.file)
        ? passage.research.anchor
        : (passage.heading ?? passage.research.anchor)
      const group = sections.get(key) ?? []
      if (group.length < 3) group.push(passage)
      sections.set(key, group)
    }
    const groups = [...sections.values()].sort(
      ([a], [b]) =>
        order.indexOf(headingSection(a?.heading)) - order.indexOf(headingSection(b?.heading)),
    )
    const maxTextPages = item.input.role === 'author' ? 10 : 4
    for (const group of groups.slice(0, maxTextPages)) {
      const [first] = group
      const section = headingSection(first!.heading)
      pages.push({
        location: first!.research,
        role: item.input.role,
        passages: group,
        content: { kind: 'passages', passages: group, section },
        ...(first!.heading ? { title: first!.heading } : {}),
      })
    }
    if (groups.length > maxTextPages)
      warnings.push(
        `${item.input.file}: included ${maxTextPages} of ${groups.length} source sections or text anchors.`,
      )
    pages.push(...assetPages(item, passages, warnings))
    if (item.input.role === 'author' && pages.length === before) {
      throw new CliError(
        EXIT.conversion,
        `No verifiable material could be read from the selected main manuscript: ${item.input.file}`,
        { warnings },
      )
    }
  }
  if (!pages.length)
    throw new CliError(
      EXIT.conversion,
      'No verifiable text or editable research assets were extracted.',
      { warnings },
    )
  if (pages.length > 180)
    throw new CliError(
      EXIT.conversion,
      `The selected materials require ${pages.length} slides. Limit the selection to 180 slides or split the presentation.`,
      { warnings },
      { reason: 'resource_limit' },
    )
  return pages
}

function chooseLanguage(
  evidence: readonly ResearchEvidence[],
  requested: ResearchLanguage,
): Locale {
  if (requested !== 'auto') return requested
  const author = evidence.find((item) => item.input.role === 'author')
  const sample = (author ? [author] : evidence)
    .flatMap((item) => item.passages.slice(0, 8))
    .map((p) => p.excerpt)
    .join(' ')
    .slice(0, 10_000)
  const han = sample.match(/\p{Script=Han}/gu)?.length ?? 0
  const latin = sample.match(/\p{Script=Latin}/gu)?.length ?? 0
  return han * 2 > latin ? 'zh' : 'en'
}

function isDark(color: string | undefined): boolean {
  if (!color || !/^#[a-f0-9]{6}$/iu.test(color)) return false
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(color.slice(i, i + 2), 16))
  return r! * 0.213 + g! * 0.715 + b! * 0.072 < 130
}

async function nativeWorkbookMatches(
  opened: OpenedPptx,
  slide: Slide,
  chart: ChartElement,
  data: SceneDataset,
): Promise<boolean> {
  const { archive } = opened
  const findPart = (owner: string, id: string | undefined, suffix: string) => {
    const rel = id ? archive.readRels(owner).get(id) : undefined
    if (rel?.targetMode === 'External' || !rel?.type.endsWith('/' + suffix)) return
    return rel.target.startsWith('/')
      ? rel.target.slice(1)
      : posix.normalize(posix.join(posix.dirname(owner), rel.target))
  }
  const chartId = /<c:chart\b[^>]*\br:id="([^"]+)"/.exec(chart.anchor.originalXml)?.[1]
  const chartPart = findPart(slide.path, chartId, 'chart')
  if (!chartPart) return false
  const workbookId = /<c:externalData\b[^>]*\br:id="([^"]+)"/.exec(
    archive.readText(chartPart) ?? '',
  )?.[1]
  const workbookPart = findPart(chartPart, workbookId, 'package')
  const workbook = workbookPart ? archive.readBytes(workbookPart) : undefined
  if (!workbook) return false
  const { snapshot } = await readBasicWorkbook(Buffer.from(workbook))
  const sheet = snapshot.sheets[0]
  if (!sheet || snapshot.sheets.length !== 1) return false
  const value = (row: number, column: number) => sheet.cells[formatAddress(row, column)]?.value
  return (
    data.categories.every((category, row) => value(row + 1, 0) === category) &&
    data.series.every(
      (series, col) =>
        value(0, col + 1) === series.name &&
        series.values.every((number, row) => value(row + 1, col + 1) === number),
    )
  )
}

export async function buildResearchSlides(
  evidence: readonly ResearchEvidence[],
  options: { scenario: ResearchScenario; language: ResearchLanguage; templateBytes?: Uint8Array },
) {
  const warnings = evidence.flatMap((item) =>
    item.warnings.map((message) => `${item.input.file}: ${message}`),
  )
  const pages = choosePages(evidence, options.scenario, warnings)
  const locale = chooseLanguage(evidence, options.language)
  const copy = strings[locale]
  const purpose = scenarios[options.scenario][locale]
  const title =
    evidence
      .find((item) => item.input.role === 'author')
      ?.input.file.split('/')
      .at(-1)
      ?.replace(/\.[^.]+$/u, '') ?? copy.deck
  const template = options.templateBytes ? await openPptx(options.templateBytes) : undefined
  const geometry = template ? readTemplateGeometry(template, pages.length) : undefined
  const canvas = { ...(geometry?.canvas ?? { width: 960, height: 540 }), unit: 'pt' as const }
  const tokens = {
    fontFamily: locale === 'zh' ? 'Microsoft YaHei' : 'Arial',
    fallbackFonts: ['Aptos', 'Arial', 'Microsoft YaHei'],
    background: '#F8FAFC',
    foreground: '#172B42',
    accent: '#256365',
    titlePt: 28,
    bodyPt: 17,
    sourcePt: 11,
    marginPt: 28,
  }
  const sources: TrustedLedger['sources'] = []
  const claims: TrustedLedger['claims'] = []
  const requirements: TrustedLedger['requirements'] = []
  const datasets: SceneDataset[] = []
  const assets: SceneAsset[] = []
  const slideList: SceneSlide[] = []
  const sourceLocations = new Map<string, ResearchLocation>()
  const datasetLocations = new Map<string, ResearchLocation>()
  const tableLocations = new Map<string, ResearchLocation>()
  const chartData = new Map<string, SceneDataset>()
  const imageAssets = new Map<string, Image>()
  const equations = new Map<string, Equation>()
  const pageSources: Record<string, SlideSourceExcerpt[]> = {}
  const recordSource = (location: ResearchLocation) => {
    const id = `src-${sha256(JSON.stringify(location)).slice(0, 40)}`
    if (!sourceLocations.has(id)) {
      sourceLocations.set(id, location)
      sources.push({
        id,
        kind: 'document',
        label: location.sourcePath.split('/').at(-1)!,
        locator: location.anchor,
        snapshotRevision: location.sha256,
      })
    }
    return id
  }

  for (const [index, page] of pages.entries()) {
    const id = `page-${index + 1}`
    const { location, content } = page
    const sourceId = recordSource(location)
    const safe = geometry?.pages[index]?.safeArea ?? {
      x: 28,
      y: 24,
      width: canvas.width - 56,
      height: canvas.height - 48,
    }
    const scale = Math.min(safe.width / 860, safe.height / 440, 1.15)
    if (!Number.isFinite(scale) || scale < 0.36)
      throw new CliError(
        EXIT.conversion,
        `Template page ${index + 1} has too little clear space for editable slide content.`,
      )
    const dark = isDark(geometry?.pages[index]?.backgroundColor)
    const foreground = dark ? '#F8FAFC' : tokens.foreground
    const accent = dark ? '#9DD9CF' : tokens.accent
    const x = safe.x + 8 * scale
    const y = safe.y + 8 * scale
    const width = safe.width - 16 * scale
    const footY = safe.y + safe.height - 27 * scale
    const frame = { x, y: y + 88 * scale, width, height: footY - y - 101 * scale }
    const header =
      page.title?.trim() ||
      (content.kind === 'passages' ? copy[content.section] : copy[content.kind])
    const pageTitle =
      quoteAtMost(header, 92) || (content.kind === 'passages' ? copy.other : copy[content.kind])
    const sourceIds = new Set([sourceId])
    const claimIds: string[] = []
    const elements: SceneElement[] = []
    const text = (
      name: string,
      value: string,
      box: SceneBox,
      role: SceneElement['role'],
      font: number,
      color = foreground,
      bold = false,
      binding: string[] = [],
    ) => {
      elements.push({
        id: `${id}-${name}`,
        type: 'text',
        editableKind: 'native-text',
        role,
        z: elements.length,
        sourceIds: [sourceId],
        claimIds: binding,
        box,
        runs: [{ text: value, bold }],
        fontFamily: tokens.fontFamily,
        fontSizePt: font * scale,
        color,
        align: 'left',
        paddingPt: 0,
        lineHeight: 1.1,
      })
    }
    text(
      'section',
      `${purpose}  /  ${copy[page.role]}`,
      { x, y, width, height: 19 * scale },
      'label',
      11,
      accent,
      true,
    )
    text(
      'title',
      pageTitle,
      { x, y: y + 22 * scale, width, height: 58 * scale },
      'title',
      26,
      foreground,
      true,
    )
    const rule = { x, y: y + 80 * scale, width: 68 * scale, height: 2 * scale }
    elements.push({
      id: `${id}-rule`,
      type: 'shape',
      editableKind: 'native-shape',
      shape: 'rect',
      role: 'decoration',
      sourceIds: [],
      claimIds: [],
      z: elements.length,
      box: rule,
      fill: accent,
    })
    const excerpts = page.passages.slice(0, 3).flatMap((p) => {
      const excerpt = quoteAtMost(p.excerpt, 460)
      return excerpt ? [{ ...p, excerpt }] : []
    })
    if (content.kind === 'passages') {
      const spacious = frame.height / scale >= 225
      const visible = excerpts.slice(0, spacious ? 3 : 2)
      const slot = frame.height / Math.max(1, visible.length)
      for (const [number, p] of visible.entries()) {
        const excerpt = quoteAtMost(
          p.excerpt,
          visible.length === 1 ? 460 : visible.length === 2 ? 300 : 215,
        )
        if (!excerpt) continue
        const claimId = `${id}-claim-${number + 1}`
        const textId = `quote-${number + 1}`
        const sid = recordSource(p.research)
        sourceIds.add(sid)
        claimIds.push(claimId)
        claims.push({ id: claimId, text: excerpt, sourceIds: [sid], required: true })
        const box = { x, y: frame.y + number * slot, width, height: slot - 7 * scale }
        text(textId, excerpt, box, 'body', 16, foreground, false, [claimId])
        elements.at(-1)!.sourceIds = [sid]
        requirements.push({
          id: `${id}-require-${number + 1}`,
          kind: 'exact-text',
          slideId: id,
          elementId: `${id}-${textId}`,
          claimId,
          expectedText: excerpt,
          minFontPt: 16 * scale,
        })
      }
    } else {
      const base = {
        id: `${id}-evidence`,
        z: elements.length,
        sourceIds: [sourceId],
        claimIds: [],
        role: 'evidence' as const,
        box: frame,
      }
      switch (content.kind) {
        case 'image': {
          const assetId = `${id}-asset`
          imageAssets.set(assetId, content.asset)
          assets.push({
            id: assetId,
            resourceId: assetId,
            kind: 'source-figure',
            sha256: content.asset.sha256,
            sourceIds: [sourceId],
            preserveOriginal: true,
          })
          elements.push({
            ...base,
            type: 'image',
            editableKind: 'editable-image',
            assetRef: assetId,
            fit: 'contain',
            alt: pageTitle,
          })
          break
        }
        case 'equation':
          equations.set(base.id, content.equation)
          elements.push({
            ...base,
            type: 'equation',
            editableKind: 'native-equation',
            latex: '',
            fontSizePt: 26 * scale,
            color: foreground,
          })
          break
        case 'chart': {
          const dataRef = `${id}-dataset`
          const dataset = { ...content.dataset.data, id: dataRef, sourceIds: [sourceId] }
          datasets.push(dataset)
          datasetLocations.set(dataRef, location)
          chartData.set(base.id, dataset)
          elements.push({
            ...base,
            type: 'chart',
            editableKind: 'native-chart',
            chartType: 'column',
            dataRef,
            ...(content.categoryTitle ? { categoryAxisTitle: content.categoryTitle } : {}),
            showLegend: dataset.series.length > 1,
            fontSizePt: Math.max(7, 12 * scale),
          })
          break
        }
        case 'table': {
          tableLocations.set(base.id, location)
          const cols = content.rows[0]!.length
          const font = (cols > 4 ? 12 : 15) * scale
          elements.push({
            ...base,
            type: 'table',
            editableKind: 'native-table',
            rows: content.rows,
            headerRows: 1,
            columnWidthsPt: Array.from({ length: cols }, () => width / cols),
            fontSizePt: font,
            verticalAlign: 'middle',
            color: '#172B42',
            fill: '#F1F5F9',
            headerColor: '#FFFFFF',
            headerFill: '#256365',
            borderColor: '#D4E1E7',
            borderWidthPt: 0.5,
          })
          break
        }
      }
    }
    const locators = [
      ...new Set([location.anchor, ...excerpts.map((p) => p.research.anchor)]),
    ].join(' · ')
    const panel = content.kind === 'table' && content.panel ? ` · ${content.panel}` : ''
    const footer = `${copy.source}  ${location.sourcePath.split('/').at(-1)} · ${locators}${panel}`
    text(
      'source',
      quoteAtMost(footer, 155) || locators,
      { x, y: footY, width, height: 22 * scale },
      'source',
      10.5,
      accent,
    )
    pageSources[id] = [
      ...excerpts.map(({ document, excerpt, research }) => ({ document, excerpt, research })),
      ...(content.kind === 'passages'
        ? []
        : [{ document: location.sourcePath.split('/').at(-1)!, excerpt: '', research: location }]),
    ]
    slideList.push({
      id,
      title: pageTitle,
      purpose,
      sourceIds: Array.from(sourceIds),
      claimIds,
      elements,
      notes: {
        text: excerpts.map((p) => p.excerpt).join('\n\n'),
        sourceIds: Array.from(sourceIds),
        academic: { locale },
      },
    })
  }

  const deckKey = sha256(
    JSON.stringify([
      options.scenario,
      locale,
      evidence.map((item) => [item.input.file, item.input.role, item.sourceSha256]),
    ]),
  ).slice(0, 32)
  const ledger: TrustedLedger = {
    schemaVersion: '1.0',
    ledgerId: `ledger-${deckKey}`,
    revision: 1,
    sourceStatus: 'source-grounded',
    sources,
    claims,
    datasets,
    slideOrder: slideList.map((slide) => slide.id),
    requirements,
  }
  const scene: Scene = {
    schemaVersion: '2.0',
    deckId: `research-${deckKey}`,
    title,
    mode: 'native',
    canvas,
    tokens,
    sources,
    claims,
    assets,
    datasets,
    slides: slideList,
    ledgerRef: { id: ledger.ledgerId, revision: ledger.revision, sha256: ledgerHash(ledger) },
  }
  const compiled = await compileSceneNative(scene, ledger, {
    ...(options.templateBytes ? { templateBytes: options.templateBytes } : {}),
    resolveAsset: async (id) => imageAssets.get(id)!,
    resolveWordEquation: (_slide, id) => equations.get(id),
    resolveDatasetSource: (id) => datasetLocations.get(id),
    resolveTableSource: (_, id) => tableLocations.get(id),
    resolveClaimSource: (id) => sourceLocations.get(id),
    pageSources,
    academicNotes: true,
  }).catch((error) => {
    if (!(error instanceof SceneCompileError)) throw error
    throw new CliError(EXIT.conversion, `${error.code}: ${error.message}`, {
      ...(error.elementId ? { element: error.elementId } : {}),
    })
  })

  for (const mapping of compiled.objectMap.filter(
    (entry) => entry.kind === 'equation' || entry.kind === 'chart',
  )) {
    const index = compiled.compiledSlideIds.indexOf(mapping.slideId)
    const slide = compiled.opened.deck.slides[index]!
    const native = slide.elements.find((element) => matchesElementRef(element, mapping.nativeId))
    if (mapping.kind === 'equation') {
      const omml =
        native && (native.type === 'text' || native.type === 'shape')
          ? native.text?.paragraphs
              .flatMap((paragraph) => paragraph.runs)
              .find((run) => run.equation)?.equation?.omml
          : undefined
      if (omml !== standaloneWordEquation(equations.get(mapping.semanticId)!.omml))
        throw new CliError(
          EXIT.conversion,
          `Original Word equation did not survive PPTX readback on slide ${index + 1}.`,
        )
    } else if (
      native?.type !== 'chart' ||
      !(await nativeWorkbookMatches(
        compiled.opened,
        slide,
        native,
        chartData.get(mapping.semanticId)!,
      ))
    ) {
      throw new CliError(
        EXIT.conversion,
        `Embedded chart workbook changed the source values on slide ${index + 1}.`,
      )
    }
  }
  return { compiled, locale, warnings }
}
