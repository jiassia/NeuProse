import { SceneValidationError, type SceneDataset, type SceneSlide } from './scene-contract'
import { ACADEMIC_NOTE_LABELS, estimateNotesSeconds } from './speaking-plan'
import {
  readResearchLocation,
  type ResearchLocation,
  type SlideSourceExcerpt,
} from './slide-evidence'

const messages = {
  en: {
    seconds: 's',
    unknown: 'unavailable (no speaking script)',
    missing: 'Defense practice unavailable. No verified source passage was bound to this slide.',
    question: 'Question',
    answer: 'Answer',
    source: 'Source',
    chartValue: (category: string, series: string) => `What value is recorded for “${category}” in the “${series}” series?`,
    assetPrompts: {
      chart: 'Where can the data behind this chart be checked?',
      image: 'Where can the original image or figure be checked?',
      equation: 'Where can this equation be compared with the original?',
      table: 'Where can the original table be checked?',
    },
    assetScripts: {
      chart: 'Review the recorded values shown in the chart.',
      image: 'Look at the original image shown on this slide.',
      equation: 'Read the displayed equation alongside its original expression.',
      table: 'Review the entries in the displayed source table.',
    },
    prompts: [
      'What evidence can you cite for the main point on this slide?',
      'What additional evidence can you cite if asked to expand on this slide?',
    ],
  },
  zh: {
    seconds: '秒',
    unknown: '待估（缺少讲稿）',
    missing: '暂无可核验的答辩问答。本页尚未绑定已核验的来源摘录。',
    question: '问题',
    answer: '回答',
    source: '来源',
    chartValue: (category: string, series: string) => `“${series}”系列中，“${category}”的原始数值是多少？`,
    assetPrompts: {
      chart: '可以在哪里核对这张图表的数据？',
      image: '可以在哪里核对这幅原图？',
      equation: '可以在哪里对照原始公式？',
      table: '可以在哪里核对这张原表？',
    },
    assetScripts: {
      chart: '请看图表展示的原始记录值。',
      image: '请看本页展示的来源原图。',
      equation: '可以把本页公式与原始表达式对照阅读。',
      table: '请看本页展示的原始表格条目。',
    },
    prompts: ['哪条证据支持本页的主要观点？', '如果被要求进一步解释本页内容，还可以引用哪条证据？'],
  },
  'zh-TW': {
    seconds: '秒',
    unknown: '待估（缺少講稿）',
    missing: '暫無可查證的答辯問答。本頁尚未繫結已查證的來源摘錄。',
    question: '問題',
    answer: '回答',
    source: '來源',
    chartValue: (category: string, series: string) => `「${series}」數列中，「${category}」的原始數值是多少？`,
    assetPrompts: {
      chart: '可以在哪裡核對這張圖表的資料？',
      image: '可以在哪裡核對這幅原圖？',
      equation: '可以在哪裡比對原始公式？',
      table: '可以在哪裡核對這張原始表格？',
    },
    assetScripts: {
      chart: '請看圖表呈現的原始記錄值。',
      image: '請看本頁呈現的來源原圖。',
      equation: '可以把本頁公式與原始運算式比對閱讀。',
      table: '請看本頁呈現的原始表格項目。',
    },
    prompts: ['哪項證據支持本頁的主要觀點？', '如果被要求進一步解釋本頁內容，還可以引用哪項證據？'],
  },
} as const

type GroundedQuestion = { question: string; answer: string; source: ResearchLocation }
export type AcademicAssetEvidence = { source: ResearchLocation } & (
  | { kind: 'chart'; data: SceneDataset }
  | { kind: 'image' | 'equation' | 'table' }
)

function chartQuestion(
  assets: readonly AcademicAssetEvidence[],
  copy: (typeof messages)[keyof typeof messages],
): GroundedQuestion | undefined {
  const oneLine = (text: string) => text.replace(/\s+/g, ' ').trim()
  for (const asset of assets) {
    if (asset.kind !== 'chart') continue
    for (const series of asset.data.series) {
      const name = oneLine(series.name)
      if (!name) continue
      const index = series.values.findIndex((value, offset) =>
        value !== null && Number.isFinite(value) && !!oneLine(asset.data.categories[offset] ?? ''),
      )
      if (index === -1) continue
      const value = series.values[index]!
      const unit = oneLine(asset.data.unit)
      return {
        question: copy.chartValue(oneLine(asset.data.categories[index]!), name),
        answer: (Object.is(value, -0) ? '-0' : String(value)) + (unit ? ' ' + unit : ''),
        source: asset.source,
      }
    }
  }
}

/** Keep a verbatim excerpt from splitting a word, signed number, or decimal value. */
export function containsResearchQuote(passage: string, quote: string): boolean {
  if (!quote.trim()) return false
  const startsWord = /^[\p{Script=Latin}\p{N}]/u.test(quote)
  const endsWord = /[\p{Script=Latin}\p{N}]$/u.test(quote)
  const startsNumber = /^\p{N}/u.test(quote)
  const endsNumber = /\p{N}$/u.test(quote)
  for (let index = passage.indexOf(quote); index >= 0; index = passage.indexOf(quote, index + 1)) {
    const end = index + quote.length
    const before = passage.slice(Math.max(0, index - 4), index)
    const after = passage.slice(end, end + 4)
    if (
      (startsWord && /[\p{Script=Latin}\p{N}]$/u.test(before)) ||
      (endsWord && /^[\p{Script=Latin}\p{N}]/u.test(after)) ||
      (startsNumber && /(?:[+−-]|\p{N}[.,])$/u.test(before)) ||
      (endsNumber && /^[.,]\p{N}/u.test(after))
    )
      continue
    return true
  }
  return false
}

function isStructuredRow(excerpt: string): boolean {
  if (!excerpt.trimStart().startsWith('[')) return false
  try {
    return Array.isArray(JSON.parse(excerpt))
  } catch {
    return false
  }
}

/** Pass only host-verified passages and native assets bound to this slide. */
export function buildAcademicSlideNotes(
  page: Pick<SceneSlide, 'id' | 'title' | 'notes'>,
  verifiedExcerpts: readonly SlideSourceExcerpt[],
  publishedSources = '',
  verifiedAssets: readonly AcademicAssetEvidence[] = [],
): { text: string; durationSeconds: number | null; questions: GroundedQuestion[] } {
  const passages = verifiedExcerpts.flatMap(({ excerpt, research, tableRow }) => {
    const source = readResearchLocation(research)
    return source && excerpt.trim() && tableRow === undefined && !isStructuredRow(excerpt)
      ? [{ answer: excerpt, source }]
      : []
  })
  const locale =
    page.notes.academic?.locale ??
    (/\p{Script=Han}/u.test(page.notes.text.trim() || page.title) ? 'zh' : 'en')
  const copy = messages[locale]
  const labels = ACADEMIC_NOTE_LABELS[locale]
  const supplied = page.notes.academic?.questions
  let questions: GroundedQuestion[]
  let fallbackScript: string | undefined
  if (supplied) {
    questions = supplied.map(({ question, answer, source }, index) => {
      const match = passages.find(
        (passage) =>
          passage.source.sha256 === source.sha256 &&
          passage.source.anchor === source.anchor &&
          containsResearchQuote(passage.answer, answer),
      )
      if (!question.trim() || !answer.trim() || !match) {
        throw new SceneValidationError(
          'NOTES_SOURCE_UNVERIFIED',
          page.id + '.notes.academic.questions[' + index + ']',
          'Provide an answer quoted from a verified passage bound to this slide at the specified source revision and anchor.',
        )
      }
      return { question, answer, source: match.source }
    })
    fallbackScript = questions[0]?.answer
  } else {
    const assets = verifiedAssets.filter(asset => readResearchLocation(asset.source))
    const numeric = chartQuestion(assets, copy)
    const distinct = new Map<string, (typeof passages)[number]>()
    for (const passage of passages) {
      const text = passage.answer.replace(/\s+/g, ' ').trim()
      if (!distinct.has(text)) distinct.set(text, passage)
      if (distinct.size === (numeric ? 1 : 2)) break
    }
    questions = [...distinct.values()].map((passage, index) => ({
      ...passage,
      question: copy.prompts[index]!,
    }))
    if (numeric) questions.unshift(numeric)
    const asset = assets[0]
    if (!questions.length && asset) {
      questions.push({
        question: copy.assetPrompts[asset.kind],
        answer: `${asset.source.sourcePath} · ${asset.source.anchor}`,
        source: asset.source,
      })
    }
    fallbackScript = distinct.values().next().value?.answer
      ?? (asset ? copy.assetScripts[numeric ? 'chart' : asset.kind] : undefined)
  }

  const script = page.notes.text.trim() ? page.notes.text : (fallbackScript ?? '')
  const durationSeconds = estimateNotesSeconds(script)
  const duration = durationSeconds === null ? copy.unknown : durationSeconds + ' ' + copy.seconds
  const practice = questions.map(({ question, answer, source }, index) =>
    [
      copy.question + ' ' + (index + 1) + '  ' + question,
      copy.answer + '  ' + answer,
      copy.source +
        '  ' +
        source.sourcePath.split('/').at(-1) +
        ' · ' +
        source.anchor +
        ' · SHA-256 ' +
        source.sha256,
    ].join('\n'),
  )
  const appendix = [
    labels.heading + '\n' + labels.duration + ' ' + duration,
    ...(practice.length ? practice : [copy.missing]),
    publishedSources,
  ]
    .filter(Boolean)
    .join('\n\n')
  return { text: script ? script + '\n\n' + appendix : appendix, durationSeconds, questions }
}
