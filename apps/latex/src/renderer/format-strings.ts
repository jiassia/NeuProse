import type { Lang } from '@neuprose/i18n'
import type { LatexFormatAction, LatexFormatFailure } from './language/latex-format'

const actions: Record<LatexFormatAction, [string, string, string]> = {
  body: ['正文', 'Body text', '內文'], title: ['论文标题', 'Paper title', '論文標題'],
  section: ['一级标题', 'Heading 1', '一級標題'], subsection: ['二级标题', 'Heading 2', '二級標題'],
  subsubsection: ['三级标题', 'Heading 3', '三級標題'], paragraphHeading: ['段落标题', 'Paragraph heading', '段落標題'],
  bold: ['加粗', 'Bold', '粗體'], italic: ['斜体', 'Italic', '斜體'], underline: ['下划线', 'Underline', '底線'],
  strike: ['删除线', 'Strikethrough', '刪除線'], emphasis: ['强调', 'Emphasis', '強調'],
  serif: ['衬线', 'Serif', '襯線'], sans: ['无衬线', 'Sans serif', '無襯線'], mono: ['等宽', 'Monospace', '等寬'],
  tiny: ['极小', 'Tiny', '極小'], small: ['小', 'Small', '小'], normal: ['标准', 'Normal', '標準'],
  large: ['大', 'Large', '大'], larger: ['更大', 'Larger', '更大'], huge: ['特大', 'Huge', '特大'],
  left: ['左对齐', 'Align left', '靠左對齊'], center: ['居中', 'Center', '置中'], right: ['右对齐', 'Align right', '靠右對齊'],
  bullets: ['项目符号', 'Bulleted list', '項目符號'], numbered: ['编号列表', 'Numbered list', '編號清單'], quote: ['引用块', 'Quote block', '引用區塊'],
  inlineMath: ['行内公式', 'Inline math', '行內公式'], displayMath: ['独立公式', 'Display math', '獨立公式'],
  subscript: ['下标', 'Subscript', '下標'], superscript: ['上标', 'Superscript', '上標'], pageBreak: ['分页', 'Page break', '分頁'],
  'color:red': ['红色', 'Red', '紅色'], 'color:blue': ['蓝色', 'Blue', '藍色'], 'color:green': ['绿色', 'Green', '綠色'], 'color:black': ['黑色', 'Black', '黑色'],
}
const failures: Record<LatexFormatFailure, [string, string, string]> = {
  unsafe: ['当前选区不能安全排版。标题和段落样式需要完整的一行或段落；注释、公式和不完整命令不改写。', 'This selection cannot be formatted safely. Use a complete line or paragraph for block styles. Comments, math and incomplete commands are left unchanged.', '無法安全排版目前的選取範圍。標題與段落樣式需要完整的一行或段落；不改寫註解、公式與不完整的指令。'],
  'title-context': ['请在主文件正文选中一整行标题，再应用论文标题。', 'Select a full title line in the main document body.', '請在主檔案內文選取完整的標題行，再套用論文標題。'],
  'title-exists': ['文档已有标题，请直接修改现有的 \\title。', 'The document already defines a title. Edit the existing \\title.', '文件已有標題，請直接修改現有的 \\title。'],
  'package-xcolor': ['字色需要主文件导言区加载 xcolor；没有修改源码。', 'Text color requires xcolor in the preamble. No source changed.', '字色需要主檔案前置區載入 xcolor；未修改原始碼。'],
  'package-ulem': ['删除线需要主文件导言区加载 ulem；没有修改源码。', 'Strikethrough requires ulem in the preamble. No source changed.', '刪除線需要主檔案前置區載入 ulem；未修改原始碼。'],
}
const labels = {
  format: ['排版', 'Format', '排版'], styles: ['样式', 'Styles', '樣式'], text: ['文字', 'Text', '文字'],
  font: ['字体', 'Typeface', '字型'], size: ['字号', 'Size', '字級'], color: ['字色', 'Text color', '字色'],
  paragraph: ['段落', 'Paragraph', '段落'], alignment: ['对齐', 'Alignment', '對齊'],
  selection: ['选区排版', 'Format selection', '選取排版'], ask: ['打开 Agent 对话', 'Open Agent chat', '開啟 Agent 對話'],
  insertChat: ['插入到对话', 'Insert into chat', '插入到對話'],
  locatePdf: ['在 PDF 中定位', 'Locate in PDF', '在 PDF 中定位'],
  cut: ['剪切', 'Cut', '剪下'], copy: ['复制', 'Copy', '複製'], paste: ['粘贴', 'Paste', '貼上'], all: ['全选', 'Select all', '全選'],
  syncReady: ['双向同步就绪', 'Source ↔ PDF ready', '雙向同步就緒'],
  syncPdfHint: ['双击或 Ctrl/⌘ + 单击 PDF，跳回源码', 'Double-click or Ctrl/⌘-click PDF to jump to source', '點兩下或 Ctrl/⌘ 加點選 PDF，跳回原始碼'],
  syncSourceHint: ['并排时点击或选择源码可定位 PDF；也可按 Ctrl/⌘ + Alt + J', 'In split view, click or select source to locate it in the PDF, or press Ctrl/⌘ + Alt + J', '並排時點選或選取原始碼可定位 PDF；也可按 Ctrl/⌘ + Alt + J'],
} as const
const languageIndex = (lang: Lang) => lang === 'zh' ? 0 : lang === 'zh-TW' ? 2 : 1
export const formatLabel = (lang: Lang, key: keyof typeof labels) => labels[key][languageIndex(lang)]
export const formatActionLabel = (lang: Lang, action: LatexFormatAction) => actions[action][languageIndex(lang)]
export const formatFailureLabel = (lang: Lang, failure: LatexFormatFailure) => failures[failure][languageIndex(lang)]
