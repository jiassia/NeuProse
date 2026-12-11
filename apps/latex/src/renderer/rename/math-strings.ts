import type { Lang } from '@neuprose/i18n'

export const mathRenameStrings = {
  "zh": ["数学变量","同名候选","请选择当前文件中要修改的位置。同名符号可能有不同含义，已应用的修改可一次撤销。","请输入单个拉丁字母（A–Z 或 a–z）。"],
  "zh-TW": ["數學變數","同名候選","請選擇目前檔案中要修改的位置。同名符號可能有不同含義，套用的修改可一次復原。","請輸入單個拉丁字母（A–Z 或 a–z）。"],
  "en": ["Math variable","Same-letter candidates","Choose each occurrence to rename in this file. The same letter can have a different meaning. Undo restores all selected edits at once.","Enter one Latin letter (A–Z or a–z)."],
} satisfies Record<Lang, [string, string, string, string]>
