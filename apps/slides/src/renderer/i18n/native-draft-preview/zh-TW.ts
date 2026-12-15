import type { zh } from './zh'

export const zhTW = {
  title: '草稿 · 唯讀預覽',
  close: '關閉預覽',
  follow: '跟隨最新',
  pages: '草稿頁面',
  page: '第 {n} 頁',
  progress: '目前版本檢查通過 {count} / {total} 頁',
  draft: '待檢查',
  refine: '待精修',
  checked: '檢查通過',
  earlier: '先前版本檢查通過',
} satisfies Record<keyof typeof zh, string>
