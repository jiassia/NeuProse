import type { Scene } from '@neuprose/pipelines/slides'
import type { FontGlyphCoverageReport, FontGlyphCoverageRun } from '../../../slides/src/main/fonts'
import { getFontIndex } from '../../../../packages/font-metrics/src/sfnt'

export function presentationFontRuns(scene: Scene): FontGlyphCoverageRun[] {
  const runs: FontGlyphCoverageRun[] = []
  for (const page of scene.slides)
    for (const element of page.elements) {
      if (element.type === 'text') {
        for (const run of element.runs)
          runs.push({
            fontFamily: element.fontFamily,
            text: run.text,
            bold: run.bold,
            italic: run.italic,
          })
      } else if (element.type === 'table') {
        for (const [index, row] of element.rows.entries())
          runs.push({
            fontFamily: scene.tokens.fontFamily,
            text: row.join(' '),
            bold: index < element.headerRows,
          })
      } else if (element.type === 'chart') {
        const dataset = scene.datasets.find((data) => data.id === element.dataRef)
        const fontFamily = element.fontFamily ?? scene.tokens.fontFamily
        if (dataset) {
          const numericValues = [
            ...(element.dataLabels ? dataset.series.flatMap((series) => series.values) : []),
            ...(element.valueAxisMin !== undefined ? [element.valueAxisMin] : []),
            ...(element.valueAxisMax !== undefined ? [element.valueAxisMax] : []),
          ].filter((value): value is number => typeof value === 'number' && Number.isFinite(value))
          runs.push({
            fontFamily,
            text: [
              ...dataset.categories,
              element.categoryAxisTitle ?? '',
              element.valueAxisTitle ?? dataset.unit,
              ...(element.showLegend ? dataset.series.map((series) => series.name) : []),
              ...numericValues.flatMap((value) => [
                String(value),
                Number.isInteger(value) ? value.toLocaleString('en-US') : String(value),
              ]),
              element.chartType !== 'pie' || element.dataLabels ? '0123456789-.,+e' : '',
            ].join(' '),
          })
        }
        if (element.title?.trim()) runs.push({ fontFamily, text: element.title, bold: true })
      }
    }
  return runs
}

const commonFamilies = [
  'Microsoft YaHei',
  'DengXian',
  'SimSun',
  'SimHei',
  'PingFang SC',
  'Heiti SC',
  'Noto Sans CJK SC',
  'Noto Sans SC',
  'Source Han Sans SC',
  'WenQuanYi Micro Hei',
  'Noto Sans CJK TC',
  'Noto Sans CJK JP',
  'Noto Sans CJK KR',
  'Arial Unicode MS',
]

function* installedCandidates(preferred: readonly string[]): Generator<string> {
  yield* preferred
  yield* commonFamilies
  for (const faces of getFontIndex().byFamily.values()) {
    for (const face of faces) {
      if (face.canonical) yield face.canonical
      yield* face.families
    }
  }
}

export interface PresentationFontReplacement {
  requestedFamily: string
  replacementFamily: string
  resolvedFamilies: string[]
  checkedCodePoints: number
  styles: { bold: boolean; italic: boolean }[]
}

export function presentationFontGuidance(
  scene: Scene,
  report: FontGlyphCoverageReport,
  check: (runs: readonly FontGlyphCoverageRun[]) => FontGlyphCoverageReport,
  candidates: (preferred: readonly string[]) => Iterable<string> = installedCandidates,
): { replacements: PresentationFontReplacement[]; searchTruncated: boolean; next: string } {
  const runs = presentationFontRuns(scene)
  const affected = [...new Set(report.missing.map((issue) => issue.fontFamily).filter(Boolean))]
  const replacements: PresentationFontReplacement[] = []
  let searchTruncated = false
  for (const family of affected) {
    const affectedRuns = runs.filter((run) => run.fontFamily === family)
    if (!affectedRuns.length) continue

    const styles = new Map<string, { bold: boolean; italic: boolean; chars: Set<string> }>()
    for (const run of affectedRuns) {
      const bold = run.bold === true,
        italic = run.italic === true
      const key = `${bold}:${italic}`
      const style = styles.get(key) ?? { bold, italic, chars: new Set<string>() }
      for (const character of run.text) style.chars.add(character)
      styles.set(key, style)
    }
    const seen = new Set<string>([family.trim().toLowerCase()])
    let tested = 0
    for (const candidate of candidates(scene.tokens.fallbackFonts)) {
      const name = candidate.trim(),
        key = name.toLowerCase()
      if (!name || seen.has(key)) continue
      seen.add(key)

      if (tested++ >= 64) {
        searchTruncated = true
        break
      }
      const checked = check(
        [...styles.values()].map((style) => ({
          fontFamily: name,
          text: [...style.chars].join(''),
          bold: style.bold,
          italic: style.italic,
        })),
      )
      if (
        checked.status !== 'passed' ||
        checked.complete !== true ||
        !checked.checkedCodePoints ||
        checked.faces.some((face) => face.substituted)
      )
        continue
      replacements.push({
        requestedFamily: family,
        replacementFamily: name,
        resolvedFamilies: [...new Set(checked.faces.map((face) => face.resolvedFamily))],
        checkedCodePoints: checked.checkedCodePoints,
        styles: [...styles.values()].map(({ bold, italic }) => ({ bold, italic })),
      })
      break
    }
  }
  return {
    replacements,
    searchTruncated,
    next: 'If the original family is not required by the user or template, use the verified replacementFamily for each affected Scene text and chart fontFamily and, where applicable, tokens.fontFamily for tables and defaults. Save the complete revised Scene with draft_put_json kind=scene; validate and measure that resource again. Compile it into the existing draft using its current revision and all affected slide IDs, render, run whole-deck ppt_check, finalize its passed attestation, publish using ppt_check.receiptResourceId, and save. Never treat this suggestion as a QA pass. If the font is required or no verified replacement is available, retain the failure and report the limitation.',
  }
}
