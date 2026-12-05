import { Text } from '@codemirror/state'
import { describe, expect, it } from 'vitest'
import { bareMathUses, detectActiveLatexFormats, formatLatex, type LatexFormatAction } from './latex-format'

const doc = (text: string) => Text.of(text.split('\n'))
it('lists isolated math letters without conflating prose, words, comments or macro arguments', () => {
  const text = ['a in prose', '$a=2$', '$$a+4$$', '$data$', '% $a$', '$\\text{a}$'].join('\n')
  const locations = bareMathUses(text, text.indexOf('a=2'))
  expect(locations.map(item => [item.line, item.expression])).toEqual([[2, 'a=2'], [3, 'a+4']])
  expect(bareMathUses(text, 0)).toEqual([])
  expect(bareMathUses(text, text.indexOf('data') + 1)).toEqual([])
})
function apply(text: string, selected: string, action: LatexFormatAction, root = false, reversed = false) {
  const from = text.indexOf(selected), to = from + selected.length
  const result = formatLatex(doc(text), reversed ? to : from, reversed ? from : to, action, root)
  if ('reason' in result) return result
  const next = [...result.changes].reverse().reduce((s, change) => s.slice(0, change.from) + change.insert + s.slice(change.to), text)
  return { text: next, selected: next.slice(Math.min(result.anchor, result.head), Math.max(result.anchor, result.head)), reversed: result.anchor > result.head }
}

describe('LaTeX 排版变换', () => {
  it('包裹中文、保留反向选区并取消已有样式', () => {
    expect(apply('论文题目', '论文题目', 'bold', false, true)).toEqual({ text: '\\textbf{论文题目}', selected: '论文题目', reversed: true })
    expect(apply('\\textbf{论文题目}', '论文题目', 'bold')).toMatchObject({ text: '论文题目', selected: '论文题目' })
    expect(detectActiveLatexFormats(doc('\\textbf{论文题目}'), 8, 12).has('bold')).toBe(true)
  })
  it('切换章节、字号和对齐方式时不重复嵌套', () => {
    expect(apply('\\section{论文题目}', '论文题目', 'subsection')).toMatchObject({ text: '\\subsection{论文题目}' })
    expect(apply('\\section{论文题目}', '论文题目', 'body')).toMatchObject({ text: '论文题目' })
    expect(apply('{\\small 论文题目}', '论文题目', 'large')).toMatchObject({ text: '{\\large 论文题目}' })
    expect(apply('\\begin{center}\n论文题目\n\\end{center}', '论文题目', 'right')).toMatchObject({ text: '\\begin{flushright}\n论文题目\n\\end{flushright}' })
  })
  it('在完整行内样式外切换对齐，并保留文字选区', () => {
    const title = '论文题目'
    const bold = `\\textbf{${title}}`
    const centered = `\\begin{center}\n${bold}\n\\end{center}`
    const right = `\\begin{flushright}\n${bold}\n\\end{flushright}`
    expect(apply(bold, title, 'center', false, true)).toEqual({ text: centered, selected: title, reversed: true })
    const from = centered.indexOf(title)
    expect(detectActiveLatexFormats(doc(centered), from, from + title.length)).toEqual(new Set(['bold', 'center']))
    expect(apply(centered, title, 'right')).toMatchObject({ text: right, selected: title })
    expect(apply(right, title, 'right')).toMatchObject({ text: bold, selected: title })
  })
  it('把完整的加粗文字转为章节标题，不丢失加粗或选区', () => {
    expect(apply('\\textbf{论文题目}', '论文题目', 'section')).toMatchObject({
      text: '\\section{\\textbf{论文题目}}', selected: '论文题目',
    })
  })
  it('选区只覆盖部分样式或行内容时，不扩大到整行', () => {
    for (const text of ['\\textbf{我的论文题目}', '前言 \\textbf{论文题目}']) {
      expect(apply(text, '论文题目', 'center')).toEqual({ reason: 'unsafe' })
    }
  })
  it('允许空选区写入行内模板，将光标保留在括号内', () => {
    expect(formatLatex(doc('甲乙'), 1, 1, 'italic')).toEqual({ changes: [{ from: 1, to: 1, insert: '\\textit{}' }], anchor: 9, head: 9 })
  })
  it('在主文件导言区建立论文标题，在原标题行渲染', () => {
    const text = '\\documentclass{article}\n\\begin{document}\n论文题目\n正文\n\\end{document}'
    expect(apply(text, '论文题目', 'title', true)).toMatchObject({ text: text.replace('\\begin{document}', '\\title{论文题目}\n\\begin{document}').replace('\n论文题目\n', '\n\\maketitle\n'), selected: '论文题目' })
    expect(apply(text, '论文题目', 'title')).toEqual({ reason: 'title-context' })
    expect(apply(text.replace('\\begin{document}', '\\title{旧标题}\n\\begin{document}'), '论文题目', 'title', true)).toEqual({ reason: 'title-exists' })
  })
  it('拦截注释、原样文本、公式、残缺结构及带星号或短标题的改写', () => {
    for (const text of ['% 论文题目', '\\verb|论文题目|', '\\begin{verbatim}\n论文题目\n\\end{verbatim}', '$\\alpha 论文题目$', '$未闭合\n论文题目', '\\unknown{论文题目']) {
      expect(apply(text, '论文题目', 'bold')).toEqual({ reason: 'unsafe' })
    }
    for (const text of ['\\section*{论文题目}', '\\section[简称]{论文题目}', '正文中的论文题目']) {
      expect(apply(text, '论文题目', 'subsection')).toEqual({ reason: 'unsafe' })
    }
    expect(apply('\\(x+y\\)', 'x+y', 'inlineMath')).toMatchObject({ text: 'x+y' })
  })
  it('有宏包才插入字色和删除线，不编辑导言区', () => {
    expect(apply('正文', '正文', 'color:red')).toEqual({ reason: 'package-xcolor' })
    expect(apply('正文', '正文', 'strike')).toEqual({ reason: 'package-ulem' })
    const text = '\\documentclass{article}\n\\usepackage[normalem]{ulem,xcolor}\n\\begin{document}\n正文\n\\end{document}'
    expect(apply(text, '正文', 'strike')).toMatchObject({ text: text.replace('正文', '\\sout{正文}') })
    expect(apply(text, '正文', 'color:blue')).toMatchObject({ text: text.replace('正文', '\\textcolor{blue}{正文}') })
  })
})
