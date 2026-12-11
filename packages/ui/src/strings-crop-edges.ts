import type { Lang } from '@neuprose/i18n'
import type { CropEdge } from './image-dialogs'

export const CROP_EDGE_LABELS: Record<Lang, Record<CropEdge, string>> = {
  zh: {
    nw: '左上边缘',
    n: '上边缘',
    ne: '右上边缘',
    e: '右边缘',
    se: '右下边缘',
    s: '下边缘',
    sw: '左下边缘',
    w: '左边缘',
  },
  en: {
    nw: 'Top left edge',
    n: 'Top edge',
    ne: 'Top right edge',
    e: 'Right edge',
    se: 'Bottom right edge',
    s: 'Bottom edge',
    sw: 'Bottom left edge',
    w: 'Left edge',
  },
  'zh-TW': {
    nw: '左上邊緣',
    n: '上邊緣',
    ne: '右上邊緣',
    e: '右邊緣',
    se: '右下邊緣',
    s: '下邊緣',
    sw: '左下邊緣',
    w: '左邊緣',
  },
}
