import { Extension } from '@tiptap/core'
import type { Editor, Range } from '@tiptap/core'
import { Suggestion } from '@tiptap/suggestion'
import type { SuggestionProps } from '@tiptap/suggestion'
import type { V2IconName } from '@neuprose/ui'
import type { StringKey } from '../i18n/locale'
import { t } from '../i18n/locale'
import { openMathCreate } from './mathEdit'
import { MERMAID_TEMPLATE } from './mermaid'
import { WAVEDROM_TEMPLATE } from './wavedrom'
import { insertFootnote } from './footnote'
import { uiOp, type MdOp } from './ops'

export interface SlashItem {
  id: string
  labelKey: StringKey
  icon: V2IconName

  keywords: string[]

  opensDialog?: boolean
  run: (editor: Editor, range: Range) => void
}

export interface SlashMenuState {
  items: SlashItem[]
  clientRect: DOMRect | null
  command: (item: SlashItem) => void
}

export interface SlashController {
  onOpen(state: SlashMenuState): void
  onUpdate(state: SlashMenuState): void
  onKeyDown(event: KeyboardEvent): boolean
  onClose(): void
}

function slashOp(op: MdOp) {
  return (editor: Editor, range: Range): void => {
    editor.chain().focus().deleteRange(range).run()
    uiOp(editor, op)
  }
}

function clear(editor: Editor, range: Range): void {
  editor.chain().focus().deleteRange(range).run()
}

export function buildSlashItems(extra?: { insertImage?: () => void }): SlashItem[] {
  const items: SlashItem[] = [
    {
      id: 'paragraph',
      labelKey: 'styleParagraph',
      icon: 'paragraph',
      keywords: ['text', 'p'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'paragraph' }),
    },
    {
      id: 'h1',
      labelKey: 'styleH1',
      icon: 'heading',
      keywords: ['heading', '#'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'heading', level: 1 }),
    },
    {
      id: 'h2',
      labelKey: 'styleH2',
      icon: 'heading',
      keywords: ['heading', '##'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'heading', level: 2 }),
    },
    {
      id: 'h3',
      labelKey: 'styleH3',
      icon: 'heading',
      keywords: ['heading', '###'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'heading', level: 3 }),
    },
    {
      id: 'bullet',
      labelKey: 'bulletList',
      icon: 'bullets',
      keywords: ['list', 'ul', '-'],
      run: slashOp({ op: 'toggleList', target: 'selection', list: 'bullet' }),
    },
    {
      id: 'ordered',
      labelKey: 'orderedList',
      icon: 'numbered',
      keywords: ['list', 'ol', '1.'],
      run: slashOp({ op: 'toggleList', target: 'selection', list: 'ordered' }),
    },
    {
      id: 'task',
      labelKey: 'taskList',
      icon: 'checklist',
      keywords: ['todo', 'checkbox', '[]'],
      run: slashOp({ op: 'toggleList', target: 'selection', list: 'task' }),
    },
    {
      id: 'quote',
      labelKey: 'styleQuote',
      icon: 'quote',
      keywords: ['blockquote', '>'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'blockquote' }),
    },
    {
      id: 'code',
      labelKey: 'styleCodeBlock',
      icon: 'code-block',
      keywords: ['codeblock', '```'],
      run: slashOp({ op: 'setBlockType', target: 'selection', type: 'codeBlock' }),
    },
    {
      id: 'table',
      labelKey: 'insertTable',
      icon: 'table',
      keywords: ['grid'],
      run: slashOp({ op: 'insertTable', after: 'selection' }),
    },
    {
      id: 'hr',
      labelKey: 'insertHr',
      icon: 'horizontal-rule',
      keywords: ['divider', 'rule', '---'],
      run: slashOp({ op: 'insertHorizontalRule', after: 'selection' }),
    },
    {
      id: 'math',
      labelKey: 'insertMathMenu',
      icon: 'equation',
      keywords: ['formula', 'equation', 'latex', 'katex', '$$'],
      opensDialog: true,
      run: (e, r) => {
        clear(e, r)
        openMathCreate(e)
      },
    },
    {
      id: 'diagram',
      labelKey: 'insertDiagram',
      icon: 'mermaid',
      keywords: ['mermaid', 'chart', 'flowchart', 'graph'],
      run: slashOp({ op: 'insertContent', after: 'selection', markdown: MERMAID_TEMPLATE }),
    },
    {
      id: 'waveform',
      labelKey: 'insertWaveform',
      icon: 'timeline',
      keywords: ['wavedrom', 'timing', 'waveform', 'signal', 'clock'],
      run: slashOp({ op: 'insertContent', after: 'selection', markdown: WAVEDROM_TEMPLATE }),
    },
    {
      id: 'footnote',
      labelKey: 'insertFootnote',
      icon: 'footnote',
      keywords: ['footnote', 'endnote', 'reference', 'citation'],
      run: (e, r) => {
        clear(e, r)
        insertFootnote(e)
      },
    },
  ]
  if (extra?.insertImage) {
    items.push({
      id: 'image',
      labelKey: 'insertImageMenu',
      icon: 'image',
      keywords: ['picture', 'img', 'photo'],
      opensDialog: true,
      run: (e, r) => {
        clear(e, r)
        extra.insertImage!()
      },
    })
  }
  return items
}

export function filterSlashItems(items: SlashItem[], query: string): SlashItem[] {
  const q = query.trim().toLowerCase()
  if (!q) return items
  return items.filter(
    (item) =>
      item.id.includes(q) ||
      t(item.labelKey).toLowerCase().includes(q) ||
      item.keywords.some((k) => k.includes(q)),
  )
}

interface SlashOptions {
  controller: SlashController | null
  items: () => SlashItem[]
}

export const SlashCommand = Extension.create<SlashOptions>({
  name: 'slashCommand',

  addOptions() {
    return { controller: null, items: () => [] }
  },

  addProseMirrorPlugins() {
    const getController = () => this.options.controller
    const toState = (props: SuggestionProps<SlashItem>): SlashMenuState => ({
      items: props.items,
      clientRect: props.clientRect?.() ?? null,
      command: (item) => props.command(item),
    })
    return [
      Suggestion<SlashItem>({
        editor: this.editor,
        char: '/',
        pluginKey: undefined,
        allowSpaces: false,
        command: ({ editor, range, props }) => props.run(editor, range),
        items: ({ query }) => filterSlashItems(this.options.items(), query),
        render: () => ({
          onStart: (props) => getController()?.onOpen(toState(props)),
          onUpdate: (props) => getController()?.onUpdate(toState(props)),
          onKeyDown: (props) => getController()?.onKeyDown(props.event) ?? false,
          onExit: () => getController()?.onClose(),
        }),
      }),
    ]
  },
})
