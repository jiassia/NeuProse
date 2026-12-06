import { useState } from 'react'
import { Dropdown } from '@neuprose/ui'
import type { Editor } from '@tiptap/core'
import type { AgentTaskProjection } from '@neuprose/agent-runtime/ui-contracts'
import { formatTaskPrompt, type FormatModule, type FormatTemplate } from '../../shared/format-task'
import { beginFormatTask, forgetFormatTask, undoFormatTask } from './format-task'
import { useI18n } from '../i18n/locale'
import { zh } from '../i18n/format-task/zh'
import { en } from '../i18n/format-task/en'
import { zhTW } from '../i18n/format-task/zh-TW'
import './format-task.css'

const modules: FormatModule[] = ['body', 'headings', 'pagination']
const phases: Record<string, keyof typeof zh> = {
  docs_format_inspect: 'reading',
  docs_format_apply: 'applying',
  office_get_render_status: 'rendering',
  docs_format_view_page: 'rendering',
  docs_format_observe: 'reviewing',
  docs_format_finish: 'verifying',
}

export function FormatTaskPanel({
  editor,
  start,
  steer,
  stop,
  ready,
  busy,
  tasks,
  tracked,
}: {
  editor: Editor
  start(prompt: string, requestId: string): Promise<string>
  steer(runId: string, message: string): Promise<void>
  stop(): void
  ready: boolean
  busy: boolean
  tasks: readonly AgentTaskProjection[]
  tracked: boolean
}) {
  const { lang } = useI18n()
  const labels = lang === 'zh' ? zh : lang === 'zh-TW' ? zhTW : en
  const [template, setTemplate] = useState<FormatTemplate>('research')
  const [enabled, setEnabled] = useState<FormatModule[]>(modules)
  const [selection, setSelection] = useState(false)
  const [requirement, setRequirement] = useState('')
  const [notice, setNotice] = useState('')
  const [pending, setPending] = useState(false)
  const [runId, setRunId] = useState<string>()
  const [paused, setPaused] = useState(false)
  const task = tasks.find((item) => item.runId === runId)
  const tool = task?.toolCalls?.at(-1)
  const phase = tool && phases[tool.toolName]
  async function run() {
    setPending(true)
    setPaused(false)
    setNotice('')
    const id = crypto.randomUUID()
    let prepared = false
    try {
      const intent = { id, template, modules: enabled, requirement: requirement.trim() }
      beginFormatTask(editor, intent, selection)
      prepared = true
      setRunId(await start(formatTaskPrompt(intent), id))
    } catch (error) {
      if (prepared) {
        try {
          forgetFormatTask(editor)
        } catch {
          /* The task may already have been admitted. */
        }
      }
      setNotice(error instanceof Error ? error.message : String(error))
    } finally {
      setPending(false)
    }
  }
  async function togglePause() {
    if (!runId || pending) return
    setPending(true)
    try {
      await steer(runId, paused ? 'Word 自动排版 / 继续' : 'Word 自动排版 / 暂停')
      setPaused(!paused)
      setNotice(paused ? '' : labels.pauseRequested)
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error))
    } finally {
      setPending(false)
    }
  }
  function changeRecord(action: 'undo' | 'keep') {
    try {
      if (action === 'undo') undoFormatTask(editor)
      else forgetFormatTask(editor)
      setRunId(undefined)
      setNotice(action === 'undo' ? labels.undone : labels.kept)
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error))
    }
  }

  return (
    <details className="docs-format-task" data-testid="word-format-task">
      <summary>{labels.title}</summary>
      <form
        onSubmit={(event) => {
          event.preventDefault()
          void run()
        }}
      >
        <fieldset disabled={busy || pending}>
          <label>
            {labels.template}
            <Dropdown<FormatTemplate>
              value={template}
              ariaLabel={labels.template}
              options={[
                { value: 'research', label: labels.research },
                { value: 'official', label: labels.official },
              ]}
              onPick={setTemplate}
            />
          </label>
          <label>
            {labels.scope}
            <Dropdown
              value={selection ? 'selection' : 'document'}
              ariaLabel={labels.scope}
              options={[
                { value: 'document', label: labels.document },
                { value: 'selection', label: labels.selection },
              ]}
              onPick={(value) => setSelection(value === 'selection')}
            />
          </label>
          <div role="group" aria-label={labels.modules}>
            {modules.map((id) => (
              <label key={id}>
                <input
                  type="checkbox"
                  checked={enabled.includes(id)}
                  onChange={(event) => {
                    setEnabled(
                      event.target.checked
                        ? [...enabled, id]
                        : enabled.filter((module) => module !== id),
                    )
                  }}
                />
                {labels[id]}
              </label>
            ))}
          </div>
          <label>
            {labels.requirement}
            <textarea
              rows={2}
              maxLength={500}
              value={requirement}
              onChange={(event) => setRequirement(event.target.value)}
            />
          </label>
          <p>{labels.reviewNotice}</p>
          {tracked && <p>{labels.trackedNotice}</p>}
          <button type="submit" disabled={!ready || !enabled.length || tracked || Boolean(runId)}>
            {labels.start}
          </button>
          {runId && (
            <>
              <button type="button" disabled={tracked} onClick={() => changeRecord('undo')}>
                {labels.undo}
              </button>
              <button type="button" onClick={() => changeRecord('keep')}>
                {labels.keep}
              </button>
            </>
          )}
        </fieldset>
        {task && ['queued', 'running', 'waiting_tool', 'waiting_user'].includes(task.status) && (
          <>
            {task.status !== 'queued' && (
              <button type="button" disabled={pending} onClick={() => void togglePause()}>
                {paused ? labels.resume : labels.pause}
              </button>
            )}
            <button type="button" onClick={stop}>
              {labels.stop}
            </button>
          </>
        )}
        <p role="status">
          {notice ||
            (busy && phase ? labels[phase] : task?.detail || task?.progressText) ||
            (pending ? labels.starting : '')}
        </p>
      </form>
    </details>
  )
}
