import type { Lang } from '@neuprose/i18n'

// Macro name, cursor hint and supported declaration scope.
export const macroStrings = {
  "zh": ["已定义宏","选择标签、文献键或已定义的宏。","宏须在单一 TeX 文件的导言区用 newcommand 或 DeclareMathOperator 显式定义，且作用域明确。"],
  "zh-TW": ["已定義巨集","請選擇標籤、文獻鍵或已定義的巨集。","巨集須在單一 TeX 檔案的前置區以 newcommand 或 DeclareMathOperator 明確定義，且作用域明確。"],
  "en": ["Defined macro","Select a label, citation key or defined macro.","Choose a macro with one explicit newcommand or DeclareMathOperator declaration in a single TeX preamble and unambiguous scope."],
} satisfies Record<Lang, [string, string, string]>
