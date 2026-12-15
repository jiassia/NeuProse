import React from 'react'
import type { Lang } from '@neuprose/i18n'
import { PanelIcon } from './panel-icons'
import { tV3Panel } from './i18n/strings-panel'

const suggestionsByScope = {
  docs: [
    ['pencil', 'quickDocs1', 'quickDocs1Prompt'],
    ['list', 'quickDocs2', 'quickDocs2Prompt'],
    ['search', 'quickDocs3', 'quickDocs3Prompt'],
  ],
  slides: [
    ['sparkles', 'quickSlides1', 'quickSlides1Prompt'],
    ['pencil', 'quickSlides2', 'quickSlides2Prompt'],
    ['list', 'quickSlides3', 'quickSlides3Prompt'],
  ],
  blankSlides: [
    ['pencil', 'blankSlidesEditable', 'blankSlidesEditablePrompt'],
    ['photo', 'blankSlidesVisual', 'blankSlidesVisualPrompt'],
    ['list', 'blankSlidesNotes', 'blankSlidesNotesPrompt'],
  ],
  sheets: [
    ['chart', 'quickSheets1', 'quickSheets1Prompt'],
    ['plus', 'quickSheets2', 'quickSheets2Prompt'],
    ['pencil', 'quickSheets3', 'quickSheets3Prompt'],
  ],
  markdown: [
    ['list', 'quickMarkdown1', 'quickMarkdown1Prompt'],
    ['pencil', 'quickMarkdown2', 'quickMarkdown2Prompt'],
    ['check', 'quickMarkdown3', 'quickMarkdown3Prompt'],
  ],
  latex: [
    ['pencil', 'quickLatex1', 'quickLatex1Prompt'],
    ['plus', 'quickLatex2', 'quickLatex2Prompt'],
    ['search', 'quickLatex3', 'quickLatex3Prompt'],
  ],
  pdf: [
    ['doc', 'quickPdf1', 'quickPdf1Prompt'],
    ['chart', 'quickPdf2', 'quickPdf2Prompt'],
    ['list', 'quickPdf3', 'quickPdf3Prompt'],
  ],
  workspace: [
    ['sparkles', 'quickWorkspace1', 'quickWorkspace1Prompt'],
    ['search', 'quickWorkspace2', 'quickWorkspace2Prompt'],
    ['list', 'quickWorkspace3', 'quickWorkspace3Prompt'],
  ],
  folder: [
    ['search', 'quickFolder1', 'quickFolder1Prompt'],
    ['sparkles', 'quickFolder2', 'quickFolder2Prompt'],
    ['list', 'quickFolder3', 'quickFolder3Prompt'],
  ],
} as const

export function AgentStarters({ scope, lang, onPick, isSelected }: {
  scope: keyof typeof suggestionsByScope
  lang: Lang
  onPick: (text: string) => void
  isSelected: (instruction: string) => boolean
}): React.JSX.Element {
  return (
    <div className="asp-suggestions" data-intents={scope === 'blankSlides' || undefined}
      role="group" aria-label={tV3Panel(lang, 'agentPresets')}>
      {suggestionsByScope[scope].map(([icon, label, key]) => {
        const instruction = tV3Panel(lang, key)
        const selected = isSelected(instruction)
        return (
          <button key={key} type="button" className="asp-suggestion" title={instruction}
            aria-pressed={selected} onClick={() => onPick(instruction)}>
            <PanelIcon name={icon} size={16} />
            <span>{tV3Panel(lang, label)}</span>
            <PanelIcon name={selected ? 'check' : 'arrow-up'} size={14} />
          </button>
        )
      })}
    </div>
  )
}
