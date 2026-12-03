export type RequestedPresentationNativeKind = 'table' | 'chart' | 'flow' | 'equation'
export function requestedPresentationNativeKinds(
  prompt: string,
): RequestedPresentationNativeKind[] {
  const kindWords =
    '(?:数据表|表格|图表|柱状图|折线图|饼图|散点图|流程图|关系图|公式|方程|tables?|charts?|plots?|flowcharts?|diagrams?|equations?|formulas?)'
  const text = prompt
    .replace(
      /(?:不要|无需|不需要|不使用|without|no)\s*(?:任何)?\s*(?:表格|图表|流程图|关系图|公式|方程|tables?|charts?|flowcharts?|equations?|formulas?)/gi,
      '',
    )

    .replace(
      new RegExp(`(${kindWords})\\s*(?:或者|或是|或|\\bor\\b|/)\\s*[^，。,；;\\n]{0,8}?${kindWords}`, 'gi'),
      '$1',
    )
  return (
    [
      ['table', /(?:表格|数据表|\btables?\b)/i],
      ['chart', /(?:图表|柱状图|折线图|饼图|散点图|\bcharts?\b|\bplots?\b)/i],
      ['flow', /(?:流程图|关系图|\bflowcharts?\b|\bdiagrams?\b)/i],
      ['equation', /(?:公式|方程|\bequations?\b|\bformulas?\b)/i],
    ] as const
  )
    .filter(([, pattern]) => pattern.test(text))
    .map(([kind]) => kind)
}
