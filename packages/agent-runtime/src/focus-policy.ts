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
