function safeMetadata(value: string | undefined): string | undefined {
  const text = value?.trim()
  if (!text || text.length > 300 || /(?:https?:|file:|data:|javascript:|www\.|aislides-|[\\/<>\[\]{}])/i.test(text)) return undefined
  return text
}

export function pictureSelectionDescription(
  kind: 'picture' | 'video' | 'audio',
  name?: string,
  description?: string,
): string {
  const type = kind === 'video' ? '视频' : kind === 'audio' ? '音频' : '图片'
  const safeName = safeMetadata(name)
  const safeDescription = safeMetadata(description)
  return [type, safeName && `名称：${safeName}`, safeDescription && safeDescription !== safeName && `替代文字：${safeDescription}`]
    .filter(Boolean).join('；')
}

export function chartSelectionDescription(title?: string, categoryAxis?: string, valueAxis?: string): string {
  const items = [
    safeMetadata(title) && `标题：${safeMetadata(title)}`,
    safeMetadata(categoryAxis) && `分类轴：${safeMetadata(categoryAxis)}`,
    safeMetadata(valueAxis) && `数值轴：${safeMetadata(valueAxis)}`,
  ].filter(Boolean)
  return ['图表', ...items].join('；')
}
