import type { Lang } from '@neuprose/i18n'

const en = {
  close: 'Close', cancel: 'Cancel', insert: 'Insert', create: 'Create file', directory: 'New folder', rename: 'Rename file', delete: 'Delete file',
  template: 'LaTeX templates', templateHelp: 'Choose a starting point for a new LaTeX document.',
  symbol: 'LaTeX symbols', symbolSearch: 'Filter symbols', symbolNone: 'No matching symbols.', symbolHelp: 'Commands are inserted as-is into the current math context.',
  greek: 'Greek letters', operators: 'Operators', relations: 'Relations and sets', arrows: 'Arrows',
  table: 'Insert table', tableHelp: 'Requires the booktabs package. The first row is the header.', rows: 'Rows', columns: 'Columns',
  column: 'Column', row: 'Row', caption: 'Caption', label: 'Label', optional: 'Optional',
  figure: 'Insert figure', figureHelp: 'Requires the graphicx package. Use a project-relative image path.', figurePath: 'Image path',
  importImage: 'Import image…', importing: 'Importing…', importFailed: 'Could not import the image.', figureWidth: 'Width (% of line)',
  badPath: 'Enter a relative path with no parent traversal or special TeX delimiters.', badLabel: 'Use only letters, digits, dots, colons, underscores, or hyphens in the label.',
  bib: 'Insert BibTeX entry', bibHelp: 'Insert into a .bib file. Separate multiple authors with “and”.',
  entryType: 'Entry type', citationKey: 'Citation key', title: 'Title', author: 'Authors', year: 'Year',
  journal: 'Journal', publisher: 'Publisher', booktitle: 'Proceedings title', url: 'URL', doi: 'DOI',
  article: 'Journal article', book: 'Book', inproceedings: 'Conference paper', misc: 'Other', invalidBibKey: 'Enter a citation key using letters, digits, dots, colons, underscores, or hyphens.',
  path: 'Project-relative path', deleteHelp: (path: string) => `Delete “${path}” from this project? This cannot be undone.`,
  fileFailed: 'The file operation could not be completed.',
}

const zh: typeof en = {
  close: '关闭', cancel: '取消', insert: '插入', create: '新建文件', directory: '新建文件夹', rename: '重命名文件', delete: '删除文件',
  template: 'LaTeX 模板', templateHelp: '选择一个模板来开始撰写新的 LaTeX 文档。',
  symbol: 'LaTeX 符号', symbolSearch: '筛选符号', symbolNone: '没有匹配的符号。', symbolHelp: '命令会原样插入，适用于当前数学环境。',
  greek: '希腊字母', operators: '运算符', relations: '关系与集合', arrows: '箭头',
  table: '插入表格', tableHelp: '需要 booktabs 宏包。第一行为表头。', rows: '行数', columns: '列数',
  column: '列', row: '行', caption: '标题', label: '交叉引用标签', optional: '可选',
  figure: '插入图片', figureHelp: '需要 graphicx 宏包。请使用相对于项目的图片路径。', figurePath: '图片路径',
  importImage: '导入图片…', importing: '正在导入…', importFailed: '无法导入图片。', figureWidth: '宽度（占行宽的百分比）',
  badPath: '请输入不含父目录跳转或特殊 TeX 分隔符的相对路径。', badLabel: '标签只能含字母、数字、句点、冒号、下划线或连字符。',
  bib: '插入 BibTeX 条目', bibHelp: '插入到 .bib 文件。多位作者请用 “and” 分隔。',
  entryType: '条目类型', citationKey: '引用键', title: '标题', author: '作者', year: '年份',
  journal: '期刊', publisher: '出版社', booktitle: '会议论文集名称', url: '网址', doi: 'DOI',
  article: '期刊论文', book: '图书', inproceedings: '会议论文', misc: '其他', invalidBibKey: '引用键只能含字母、数字、句点、冒号、下划线或连字符。',
  path: '项目内相对路径', deleteHelp: path => `要从项目中删除“${path}”吗？此操作无法撤销。`,
  fileFailed: '无法完成文件操作。',
}

const tw: typeof en = {
  close: '關閉', cancel: '取消', insert: '插入', create: '新增檔案', directory: '新增資料夾', rename: '重新命名檔案', delete: '刪除檔案',
  template: 'LaTeX 範本', templateHelp: '選擇範本來撰寫新的 LaTeX 文件。',
  symbol: 'LaTeX 符號', symbolSearch: '篩選符號', symbolNone: '沒有符合的符號。', symbolHelp: '指令會原樣插入，適用於目前的數學環境。',
  greek: '希臘字母', operators: '運算子', relations: '關係與集合', arrows: '箭頭',
  table: '插入表格', tableHelp: '需要 booktabs 套件。第一列為表頭。', rows: '列數', columns: '欄數',
  column: '欄', row: '列', caption: '標題', label: '交叉引用標籤', optional: '選填',
  figure: '插入圖片', figureHelp: '需要 graphicx 套件。請使用專案內的相對圖片路徑。', figurePath: '圖片路徑',
  importImage: '匯入圖片…', importing: '正在匯入…', importFailed: '無法匯入圖片。', figureWidth: '寬度（占行寬的百分比）',
  badPath: '請輸入不含上層資料夾跳轉或特殊 TeX 分隔符號的相對路徑。', badLabel: '標籤只能含字母、數字、句點、冒號、底線或連字號。',
  bib: '插入 BibTeX 條目', bibHelp: '插入至 .bib 檔案。多位作者請以「and」分隔。',
  entryType: '條目類型', citationKey: '引用鍵', title: '標題', author: '作者', year: '年份',
  journal: '期刊', publisher: '出版社', booktitle: '會議論文集名稱', url: '網址', doi: 'DOI',
  article: '期刊論文', book: '書籍', inproceedings: '會議論文', misc: '其他', invalidBibKey: '引用鍵只能含字母、數字、句點、冒號、底線或連字號。',
  path: '專案內相對路徑', deleteHelp: path => `要從專案中刪除「${path}」嗎？此動作無法復原。`,
  fileFailed: '無法完成檔案操作。',
}

export const labelsFor = (lang: Lang) => lang === 'zh' ? zh : lang === 'zh-TW' ? tw : en
