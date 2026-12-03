import { useEffect, useRef } from 'react'
import type { Lang } from '@neuprose/i18n'
import { AiModelPicker, AiV3RuntimePanel, createFileNav, type AiModelPickerBridge } from '@neuprose/ui'
import type { LatexDiagnostic } from '../shared/ipc'

export interface LatexAgentSelection { text: string; key: string; focusToken: string }
export interface LatexAgentDraft { nonce: number; diagnostics: (LatexDiagnostic & { filePath?: string })[]; autoRun?: boolean; status?: string; selectionQuestion?: boolean }

const MODEL_BRIDGE: AiModelPickerBridge = {
  getSettings: () => window.latexApi.getAiSettings(),
  setSettings: (settings) => window.latexApi.setAiSettings(settings),
  onSettingsChanged: (handler) => window.latexApi.onAiSettingsChanged(handler),
  openModelSettings: () => window.latexApi.openAiModelSettings().catch(() => {}),
}
const NAVS = [createFileNav((path) => { void window.latexApi.openSourcePath(path).catch(() => {}) })]
export const latexSelectionLabel = (lang: Lang) => lang === 'zh' ? '所选源码' : lang === 'zh-TW' ? '所選原始碼' : 'Selected source'

export function LatexAgentDock({ open, onClose, lang, selection, onDismissSelection, draft, captureFocus, onUndo }: {
  open: boolean
  onClose: () => void
  lang: Lang
  selection?: LatexAgentSelection | null
  onDismissSelection: () => void
  draft?: LatexAgentDraft | null
  captureFocus: () => string | undefined
  onUndo: () => void
}) {
  const host = useRef<HTMLDivElement>(null)
  const focusRequest = draft?.selectionQuestion ? draft.nonce : undefined
  useEffect(() => {
    if (!open || focusRequest === undefined) return
    const frame = requestAnimationFrame(() => host.current?.querySelector<HTMLTextAreaElement>('.ai-v3-textarea')?.focus())
    return () => cancelAnimationFrame(frame)
  }, [open, focusRequest])
  const direct = draft?.autoRun === true && !draft.selectionQuestion
  const preset = draft && !draft.selectionQuestion && (direct || draft.diagnostics.length > 0) ? [
    direct ? (lang === 'en'
      ? 'Fix these LaTeX build errors directly. Read latex_get_context, latex_get_diagnostics and latex_read_log first. If the diagnostics are stale, run latex_compile before editing. Read the implicated project sources and edit only the applicable filePath, then run latex_compile to verify. If the compiler did not start, permission was denied, or the toolchain is unavailable, report the environment issue without changing sources or bypassing isolation. Do not retry indefinitely or claim success without a verified build.'
      : lang === 'zh-TW' ? '請直接修復 LaTeX 編譯錯誤。先讀取 latex_get_context、latex_get_diagnostics 和 latex_read_log；診斷若過期，先用 latex_compile 重新編譯。讀取受影響的專案原始碼，只修改對應的 filePath，再用 latex_compile 驗證。若編譯器未啟動、權限不足或工具鏈不可用，請回報環境問題，不修改原始碼、不繞過隔離。不無限重試，未經編譯驗證不可宣稱修復成功。'
      : '请直接修复 LaTeX 编译错误。先读取 latex_get_context、latex_get_diagnostics 和 latex_read_log；诊断若过期，先用 latex_compile 重新编译。读取受影响的项目源码，只修改对应的 filePath，再用 latex_compile 验证。若编译器未启动、权限不足或工具链不可用，请报告环境问题，不修改源码、不绕过隔离。不无限重试，未经编译验证不可宣称修复成功。')
      : (lang === 'en' ? 'Explain these LaTeX compiler diagnostics:' : '请分析这些 LaTeX 编译诊断：'),
    ...(draft.status ? [`status: ${draft.status}`] : []),
    ...draft.diagnostics.map(item => `- ${[item.filePath, item.line, item.column].filter(v => v !== undefined).join(':')}${item.filePath || item.line ? ' · ' : ''}${item.message}`),
  ].join('\n') : undefined

  return (
    <div ref={host} id="latex-agent-dock" className={`ai-dock latex-agent-dock${open ? '' : ' collapsed ai-dock-off'}`} inert={!open}>
      <AiV3RuntimePanel
        open={open}
        hideRail
        lang={lang}
        onCollapse={onClose}
        captureFocus={captureFocus}
        captureUnquotedFocus
        onUndo={onUndo}
        navs={NAVS}
        onOpenModelSettings={MODEL_BRIDGE.openModelSettings}
        renderModelPicker={() => <AiModelPicker bridge={MODEL_BRIDGE} lang={lang} />}
        autoRun={open && direct}
        {...(preset && draft ? { presetPrompt: preset, presetKey: draft.nonce } : {})}
        {...(selection?.text ? { scopeQuote: { label: latexSelectionLabel(lang), excerpt: selection.text, selectionKey: selection.key, focusToken: selection.focusToken, onDismiss: onDismissSelection } } : {})}
      />
    </div>
  )
}
