import type { Lang } from '@neuprose/i18n'

export type LatexTemplateId = 'chinese-paper' | 'article' | 'chinese-thesis' | 'beamer' | 'lab-report' | 'blank'

export type LatexTemplateLanguage = Extract<Lang, 'zh' | 'zh-TW' | 'en'>

export interface LatexTemplate {
  id: LatexTemplateId
  title: Record<LatexTemplateLanguage, string>
  description: Record<LatexTemplateLanguage, string>
  content: string
}

export const LATEX_TEMPLATES: readonly LatexTemplate[] = [
  {
    id: 'chinese-paper',
    title: { zh: '中文论文', 'zh-TW': '中文論文', en: 'Chinese paper' },
    description: { zh: '使用 Fandol 字体的中文论文，带摘要、公式和参考文献。', 'zh-TW': '使用 Fandol 字型的中文論文，含摘要、公式和參考文獻。', en: 'Chinese article with Fandol fonts, abstract, equations, and references.' },
    content: String.raw`% !TeX program = xelatex
\documentclass[UTF8,fontset=fandol]{ctexart}
\usepackage[a4paper,margin=2.5cm]{geometry}
\usepackage{amsmath,amssymb,graphicx,booktabs}
\title{中文论文标题}
\author{作者姓名}
\date{\today}

\begin{document}
\maketitle
\begin{abstract}
请在此撰写摘要。
\end{abstract}
\noindent\textbf{关键词：} 示例；研究

\section{引言}
请在此介绍研究背景。

\section{方法}
\begin{equation}
  E = mc^2.
\end{equation}

\section{结果与讨论}
请在此说明结果。

\section{结论}
请在此归纳主要发现。

\begin{thebibliography}{9}
\bibitem{example} 作者，\emph{文献标题}，出版年份。
\end{thebibliography}
\end{document}
`,
  },
  {
    id: 'article',
    title: { zh: '英文文章', 'zh-TW': '英文文章', en: 'English article' },
    description: { zh: '适合英文论文或短文的标准 article 文档。', 'zh-TW': '適合英文論文或短文的標準 article 文件。', en: 'Standard article for English papers and short manuscripts.' },
    content: String.raw`\documentclass[11pt]{article}
\usepackage[a4paper,margin=1in]{geometry}
\usepackage{amsmath,amssymb,graphicx,booktabs}
\title{Article Title}
\author{Author Name}
\date{\today}

\begin{document}
\maketitle
\begin{abstract}
Summarize the question, approach, and principal results here.
\end{abstract}

\section{Introduction}
Introduce the problem and the objectives.

\section{Methods}
Describe your approach.

\section{Results and Discussion}
Present your findings.

\section{Conclusion}
Summarize the main findings.
\end{document}
`,
  },
  {
    id: 'chinese-thesis',
    title: { zh: '中文学位论文', 'zh-TW': '中文學位論文', en: 'Chinese thesis' },
    description: { zh: '带摘要、目录和章节结构的通用学位论文。', 'zh-TW': '含摘要、目錄和章節架構的通用學位論文。', en: 'General thesis with an abstract, table of contents, and chapters.' },
    content: String.raw`% !TeX program = xelatex
\documentclass[UTF8,fontset=fandol,oneside]{ctexbook}
\usepackage[a4paper,margin=2.5cm]{geometry}
\usepackage{amsmath,amssymb,graphicx,booktabs}
\title{学位论文标题}
\author{作者姓名}
\date{\today}

\begin{document}
\frontmatter
\maketitle
\chapter*{摘要}
请在此撰写摘要。
\tableofcontents

\mainmatter
\chapter{绪论}
\section{研究背景}
请在此介绍研究背景。

\chapter{研究方法}
请在此介绍研究方法。

\chapter{结果与讨论}
请在此陈述并讨论研究结果。

\chapter{结论}
请在此总结主要发现。

\backmatter
\chapter*{致谢}
请在此撰写致谢。
\end{document}
`,
  },
  {
    id: 'beamer',
    title: { zh: 'Beamer 演示文稿', 'zh-TW': 'Beamer 簡報', en: 'Beamer presentation' },
    description: { zh: '包含标题页、要点和公式的宽屏幻灯片。', 'zh-TW': '包含標題頁、重點及公式的寬螢幕投影片。', en: 'Widescreen slides with a title page, bullets, and an equation.' },
    content: String.raw`\documentclass[aspectratio=169]{beamer}
\usetheme{Madrid}
\title{Presentation Title}
\author{Author Name}
\date{\today}

\begin{document}
\begin{frame}
  \titlepage
\end{frame}

\begin{frame}{Overview}
  \begin{itemize}
    \item Research question
    \item Methods and results
    \item Next steps
  \end{itemize}
\end{frame}

\begin{frame}{Key Result}
  \[
    E = mc^2.
  \]
\end{frame}
\end{document}
`,
  },
  {
    id: 'lab-report',
    title: { zh: '实验报告', 'zh-TW': '實驗報告', en: 'Lab report' },
    description: { zh: '包含实验目的、步骤、数据和结论的报告。', 'zh-TW': '包含實驗目的、步驟、數據和結論的報告。', en: 'Report with objectives, procedures, data, and conclusions.' },
    content: String.raw`% !TeX program = xelatex
\documentclass[UTF8,fontset=fandol]{ctexart}
\usepackage[a4paper,margin=2.5cm]{geometry}
\usepackage{amsmath,graphicx,booktabs}
\title{实验报告}
\author{姓名 / 学号}
\date{\today}

\begin{document}
\maketitle
\section{实验目的}
\section{仪器与材料}
\section{实验步骤}
\section{实验数据}
\begin{center}
  \begin{tabular}{lr}
    \toprule
    样本 & 测量值 \\
    \midrule
    1 & 0.00 \\
    \bottomrule
  \end{tabular}
\end{center}
\section{误差分析}
\section{结论}
\end{document}
`,
  },
  {
    id: 'blank',
    title: { zh: '空白文档', 'zh-TW': '空白文件', en: 'Blank document' },
    description: { zh: '仅保留可编译的最小文档结构。', 'zh-TW': '僅保留可編譯的最小文件結構。', en: 'A minimal, compilable document structure.' },
    content: String.raw`\documentclass{article}

\begin{document}
\null
\end{document}
`,
  },
]

export function getLatexTemplate(id: string): LatexTemplate | undefined {
  return LATEX_TEMPLATES.find(template => template.id === id)
}
