export function selectionOnlyWrites(prompt: string): boolean {
  return prompt.split(/[，,；;。\n]/u).some((clause) => {
    if (
      /(?:不要只|不必只|别只|并非仅|并非只|不是只|不只是)|\b(?:not|don't|do\s+not)\s+only\b/iu.test(
        clause,
      )
    )
      return false
    if (
      /(?:是什么(?:意思)?|什么含义|解释|说明.{0,12}(?:选项|按钮|参数))|\b(?:explain|what\s+does|meaning\s+of)\b/iu.test(
        clause,
      )
    )
      return false
    const selected = '(?:所选|选中|选定|(?:当前)?选区)'
    const edit = '(?:修改|更改|改写|编辑|润色|调整|替换|删除|加粗|格式化|处理|改|动)'
    if (
      new RegExp(`(?:仅|只)(?:需|要)?(?:对|在|为|给)?${edit}.{0,16}${selected}`, 'u').test(
        clause,
      ) ||
      new RegExp(`(?:仅|只)(?:需|要)?(?:对|在|为|给)?${selected}.{0,16}${edit}`, 'u').test(
        clause,
      ) ||
      new RegExp(`(?:不要|不得|禁止|别).{0,16}${selected}.{0,6}(?:之外|以外|外)`, 'u').test(
        clause,
      ) ||
      new RegExp(
        `${selected}.{0,6}(?:之外|以外|外).{0,8}(?:不要|不得|禁止|别).{0,8}${edit}`,
        'u',
      ).test(clause)
    )
      return true
    const englishEdit =
      /\b(?:edit|modify|change|rewrite|format|replace|delete|update|touch)\b/iu.test(clause)
    return (
      englishEdit &&
      (/\bonly\b.{0,64}\b(?:selected|selection)\b/iu.test(clause) ||
        /\b(?:selected\s+\w+(?:\s+\w+){0,4}|selection)\s+only\b/iu.test(clause) ||
        /\b(?:do\s+not|don't|never)\b.{0,64}\boutside\b.{0,24}\b(?:selected|selection)\b/iu.test(
          clause,
        ))
    )
  })
}

// Explicit author instructions for Word prose edits. Analyze the user's original request
// so a number mentioned in a workspace brief or in a retrieved source cannot enable it.
export function preserveWordNumbers(prompt: string): boolean {
  return /(?:锁定|不得改动|不要改(?:动|写|变)?|不能改(?:动|写|变)?|不改(?:动|写|变)?|保留)(?:文中|原有|所有|全部|原文中?的|原来的|现有的|任何|的|\s)*(?:数字|数值)|(?:数字|数值)(?:均|一律|全部|都)?(?:必须)?(?:保持不变|不变|不能改|不得改)|\b(?:preserve|keep|lock)\s+(?:all\s+|the\s+|original\s+|existing\s+)*(?:numbers|numeric values|figures)\b|\b(?:do not|don't|never)\s+(?:change|alter|modify)\s+(?:any\s+|the\s+|original\s+)*(?:numbers|numeric values)\b/iu.test(prompt)
}

export function writtenQuantities(text: string): string[] {
  return text.match(/[$€£¥￥]?[-+−＋－]?[\p{Nd}]+(?:[.,，．:/／–—-][\p{Nd}]+)*(?:\s?(?:个百分点|百分點|百分点|亿元|萬元|万元|美元|人民币|人民幣|倍|%|％|‰|亿|億|万|萬|元|年|月|日))?/gu) ?? []
}
