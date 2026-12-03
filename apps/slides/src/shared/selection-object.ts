const shapeNames: Record<string, string> = {
  rect: '矩形', roundRect: '圆角矩形', ellipse: '椭圆', circle: '圆形',
  triangle: '三角形', rtTriangle: '直角三角形', diamond: '菱形',
  parallelogram: '平行四边形', trapezoid: '梯形', hexagon: '六边形',
  pentagon: '五边形', line: '直线', rightArrow: '右箭头', leftArrow: '左箭头',
  upArrow: '上箭头', downArrow: '下箭头',
}

export function selectedShapeText(type: 'shape' | 'text', geometry: string | undefined, text: string): string {
  const preset = geometry && /^[A-Za-z][A-Za-z0-9]{0,63}$/.test(geometry) ? geometry : undefined
  const name = type === 'text' ? '文本框' : preset ? `形状（${shapeNames[preset] ?? preset}）` : '形状'
  return text ? `${name}；文字：${text}` : name
}

export function selectedTableText(text: string): string {
  return text ? `表格；文字：${text}` : '表格'
}

export function selectedGroupHeading(smartArt: boolean): string {
  return smartArt ? 'SmartArt' : '组合对象'
}

export function selectedPlaceholderText(kind: string): string {
  switch (kind) {
    case 'chart': return '图表'
    case 'table': return '表格'
    case 'smartart': return 'SmartArt'
    case 'ole': return '嵌入对象'
    case 'connector': return '连接线'
    case 'media': return '媒体'
    default: return '幻灯片对象'
  }
}

export function compactSelectionText(value: string): string {
  return value.replaceAll('\0', '\uFFFD').replace(/\s+/g, '').replace(/(\{\{[^{}]+\}\})\1+/g, '$1')
}

export function withheldSelectionText(mark: string): string {
  return `已遮蔽对象：{{${mark}}}`
}
