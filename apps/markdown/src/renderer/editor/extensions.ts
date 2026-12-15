import type { AnyExtension } from '@tiptap/core'
import StarterKit from '@tiptap/starter-kit'
import { Table, TableKit } from '@tiptap/extension-table'
import { OrderedList, TaskList } from '@tiptap/extension-list'
import { LooseBulletList, LooseOrderedList, LooseTaskList } from './looseLists'
import { CodeBlock } from '@tiptap/extension-code-block'
import { ReactNodeViewRenderer } from '@tiptap/react'
import { Placeholder } from '@tiptap/extensions'
import { CodeBlockView } from './CodeBlockView'
import { ImageAwareLink, LocalImage } from './localImage'
import { BlockDragHandle } from './blockDragHandle'
import { BlockKeymap } from './blockKeymap'
import { AiHighlight } from './aiHighlight'
import { AiQueueAnchors } from './aiQueueAnchors'
import { InactiveSelection } from './inactiveSelection'
import { Highlight } from './highlight'
import { HtmlComment } from './htmlComment'
import { SearchHighlight } from './searchHighlight'
import { buildMathExtensions } from './math'
import { Redaction } from './Redaction'
import {
  BlockStartEscapedParagraph,
  SelectiveEscapeMarkdown,
  withTableRendering,
} from './markdownEscape'
import { SlashCommand } from './slashCommand'
import {
  CodeSpan,
  renderFencedCode,
  StyledBold,
  StyledHardBreak,
  StyledHeading,
  StyledHorizontalRule,
  StyledItalic,
  StyledListItem,
  StyledTaskItem,
  renderTable,
} from './markdownStyleRenderers'
import { boundOrderedList, boundTable, boundTaskList } from './boundedTokenizers'
import { WikiLink, WikiLinkResolve, WikiAliasDisplay } from './wikilink'
import type { WikiLinkOptions } from './wikilink'
import type { SlashController, SlashItem } from './slashCommand'
import { WikiSuggest } from './wikiSuggest'
import type { WikiSuggestController } from './wikiSuggest'
import { WikiEmbed } from './wikiEmbed'
import { BlockLink } from './blockId'
import type { BlockLinkOptions } from './blockId'
import { WikiPasteLive } from './wikiPaste'
import { FootnoteDefinition, FootnoteNav, FootnoteReference } from './footnote'
import { t } from '../i18n/locale'

export interface BuildExtensionsOptions {
  slashController: SlashController
  slashItems: () => SlashItem[]

  wikiSuggestController?: WikiSuggestController

  wikiLink?: Partial<WikiLinkOptions>

  blockLink?: Partial<BlockLinkOptions>
}

export function buildExtensions(options: BuildExtensionsOptions): AnyExtension[] {
  return [
    StarterKit.configure({

      link: false,
      paragraph: false,

      codeBlock: false,

      underline: false,

      orderedList: false,
      bulletList: false,

      bold: false,
      italic: false,
      heading: false,
      horizontalRule: false,
      hardBreak: false,
      listItem: false,

      code: false,
    }),
    BlockStartEscapedParagraph,
    StyledBold,
    StyledItalic,
    CodeSpan,
    StyledHeading,
    StyledHorizontalRule,
    StyledHardBreak,
    StyledListItem,
    LooseBulletList,
    LooseOrderedList.extend({
      markdownTokenizer: boundOrderedList(OrderedList.config.markdownTokenizer!),
    }),
    CodeBlock.extend({
      addNodeView() {
        return ReactNodeViewRenderer(CodeBlockView)
      },

      parseMarkdown: (token, h) => {
        if (
          !/^ {0,3}(?:`{3,}|~{3,})/.test(String(token.raw ?? '')) &&
          token.codeBlockStyle !== 'indented'
        ) {
          return []
        }
        return h.createNode(
          'codeBlock',
          { language: token.lang || null },
          token.text ? [h.createTextNode(String(token.text))] : [],
        )
      },
      renderMarkdown: (node, h) =>
        renderFencedCode(
          String(node.attrs?.language ?? ''),
          node.content ? h.renderChildren(node.content) : null,
        ),
    }),
    SelectiveEscapeMarkdown,

    TableKit.configure({ table: false }),
    Table.extend({
      markdownTokenizer: boundTable(Table.config.markdownTokenizer!),
      renderMarkdown: (node, h, ctx) => withTableRendering(() => renderTable(node, h, ctx)),
    }).configure({
      resizable: false,
      renderWrapper: true,
    }),
    LooseTaskList.extend({ markdownTokenizer: boundTaskList(TaskList.config.markdownTokenizer!) }),
    StyledTaskItem.configure({ nested: true }),

    ...buildMathExtensions(),

    Highlight,
    HtmlComment,

    Redaction,
    LocalImage,

    ImageAwareLink.configure({ openOnClick: false, protocols: ['projectcite'] }),
    WikiLink,
    WikiEmbed,

    FootnoteDefinition,
    FootnoteReference,
    FootnoteNav,
    WikiLinkResolve.configure(options.wikiLink ?? {}),

    WikiAliasDisplay,

    BlockLink.configure(options.blockLink ?? {}),

    WikiPasteLive,
    WikiSuggest.configure({
      controller: options.wikiSuggestController,

      getDocumentPath: options.wikiLink?.getDocumentPath,
    }),
    BlockDragHandle,
    BlockKeymap,
    AiHighlight,
    AiQueueAnchors,
    InactiveSelection,
    SearchHighlight,
    Placeholder.configure({ placeholder: () => t('placeholder') }),
    SlashCommand.configure({
      controller: options.slashController,
      items: options.slashItems,
    }),
  ]
}
