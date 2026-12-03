export function requestedPresentationPageCount(prompt: string): number | undefined {
  const count = '(?:[0-9]{1,4}|[零〇一二两三四五六七八九十百]{1,8})'
  const afterVerb = new RegExp(
    `(?:生成|制作|创建|做|总共|共|需要|create|make|generate)\\s*(?:(?:一份|一个|一套|a|an|the)\\s*)?(${count})\\s*(?:页|张|slides?\\b|pages?\\b)`,
    'i',
  )
  const beforeDeck = new RegExp(
    `(?<![0-9零〇一二两三四五六七八九十百])(${count})\\s*(?:页|张)(?:的)?\\s*(?:(?:中文|英文|可编辑|完整)(?:的)?\\s*)*(?:pptx?|幻灯片|演示(?:文稿)?)`,
    'i',
  )

  const specimen = new RegExp(
    `${count}\\s*(?:页|张)\\s*(?:的)?\\s*(?:(?:可编辑|原生|代表性?|风格)(?:的)?\\s*)*(?:样张|样页|样稿|样例|示例页|specimen|samples?)`,
    'gi',
  )
  const text = prompt.replace(specimen, ' ')
  const value = afterVerb.exec(text)?.[1] ?? beforeDeck.exec(text)?.[1]
  if (!value) return undefined
  if (/^\d+$/.test(value)) return Number(value)
  const digits: Record<string, number> = {
    零: 0, 〇: 0, 一: 1, 二: 2, 两: 2, 三: 3, 四: 4,
    五: 5, 六: 6, 七: 7, 八: 8, 九: 9,
  }
  let total = 0, digit = 0, previousUnit = 1000, previousDigit = false
  for (const character of value) {
    if (character === '十' || character === '百') {
      const unit = character === '十' ? 10 : 100
      if (unit >= previousUnit) return undefined
      total += (digit || 1) * unit
      digit = 0
      previousDigit = false
      previousUnit = unit
    } else {
      const next = digits[character]
      if (next === undefined || (previousDigit && next !== 0)) return undefined
      digit = next
      previousDigit = next !== 0
    }
  }
  return total + digit
}
