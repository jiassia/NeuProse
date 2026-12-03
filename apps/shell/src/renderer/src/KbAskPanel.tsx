import { useEffect, useMemo, useRef, useState } from 'react'
import {
  ArrowUpRight,
  BookOpen,
  Clock,
  GitCompareArrows,
  ListChecks,
  RefreshCw,
  Sparkles,
  Star,
} from 'lucide-react'

import { type KbFileInfo } from '@neuprose/agent-core'

import {
  AiV3RuntimePanel,
  AiModelPicker,
  type AiModelPickerBridge,
  createFileNav,
} from '@neuprose/ui'

import { FileBadge } from './file-badge'
import { useI18n } from './locale'

interface ResearchStarter {
  readonly id: string
  readonly icon: 'sparkles' | 'compare' | 'checklist' | 'timeline'
  readonly labelZh: string
  readonly labelEn: string
  readonly promptZh: string
  readonly promptEn: string
}

const RESEARCH_STARTERS: readonly ResearchStarter[] = [
  {
    id: 'synthesize',
    icon: 'sparkles',
    labelZh: '深度文献综述报告',
    labelEn: 'Deep synthesis report',
    promptZh: '请检索我的星标知识库资料，按核心主题撰写一份结构化综述报告，并为每条关键结论标注来源文件。',
    promptEn: 'Search my starred library, write a structured synthesis report by theme, and cite each source file.',
  },
  {
    id: 'compare',
    icon: 'compare',
    labelZh: '多份数据交叉校验',
    labelEn: 'Cross-check figures & facts',
    promptZh: '请交叉核对知识库中多份文档的关键指标、口径差异与补充数据，列出不一致之处及对应出处。',
    promptEn: 'Cross-check key figures, definitions, and discrepancies across my starred files with source citations.',
  },
  {
    id: 'actions',
    icon: 'checklist',
    labelZh: '风险漏洞与合规排查',
    labelEn: 'Risk & compliance review',
    promptZh: '请通读知识库资料，排查潜在业务风险、逻辑缺口与待确认条款，并按严重程度给出应对建议。',
    promptEn: 'Review my starred files to identify potential risks, logic gaps, and open clauses ranked by severity.',
  },
  {
    id: 'timeline',
    icon: 'timeline',
    labelZh: '决策简报与行动路线',
    labelEn: 'Executive brief & roadmap',
    promptZh: '请将知识库中的关键进展整理为一页式决策简报，并按时间节点梳理下一阶段行动路线图。',
    promptEn: 'Distill my starred documents into a one-page executive brief with a milestone-based next-step roadmap.',
  },
]

function extOf(name: string): string {
  const idx = name.lastIndexOf('.')
  return idx >= 0 ? name.slice(idx + 1).toLowerCase() : ''
}

function StarterIcon({ kind }: { kind: ResearchStarter['icon'] }) {
  const props = { size: 14, strokeWidth: 1.75, 'aria-hidden': true as const }
  switch (kind) {
    case 'compare':
      return <GitCompareArrows {...props} />
    case 'checklist':
      return <ListChecks {...props} />
    case 'timeline':
      return <Clock {...props} />
    default:
      return <Sparkles {...props} />
  }
}

export function KbAskPanel({
  onOpenPath,
  onGoToRecents,
  onOpenModelSettings,
  variant = 'full',
}: {
  onOpenPath: (path: string) => void
  onGoToRecents: () => void
  onOpenModelSettings: () => void

  variant?: 'full' | 'companion'
}): React.JSX.Element {
  const { t, lang } = useI18n()
  const isCompanion = variant === 'companion'
  const isZh = lang === 'zh' || lang === 'zh-TW'
  const [sources, setSources] = useState<KbFileInfo[] | null>(null)
  const [sourceError, setSourceError] = useState<string>()
  const [refreshing, setRefreshing] = useState(false)
  const [draftPreset, setDraftPreset] = useState<{ text: string; nonce: number } | null>(null)
  const stageRef = useRef<HTMLDivElement>(null)

  const loadSources = () => {
    setRefreshing(true)
    return window.aiOffice
      .kbList()
      .then((files) => {
        setSources(files)
        setSourceError(undefined)
      })
      .catch((error: unknown) =>
        setSourceError(error instanceof Error ? error.message : t('askUnknownError')),
      )
      .finally(() => setRefreshing(false))
  }

  useEffect(() => {
    let disposed = false
    void window.aiOffice
      .kbList()
      .then((files) => {
        if (!disposed) setSources(files)
      })
      .catch((error: unknown) => {
        if (!disposed) {
          setSourceError(error instanceof Error ? error.message : t('askUnknownError'))
        }
      })
    return () => {
      disposed = true
    }
  }, [])

  const modelBridge = useMemo<AiModelPickerBridge>(
    () => ({
      getSettings: () => window.aiOffice.aiGetSettings(),
      setSettings: (settings) => window.aiOffice.setAiSettings(settings),
      onSettingsChanged: (handler) => window.aiOffice.onAiSettingsChanged?.(handler) ?? (() => {}),
      openModelSettings: onOpenModelSettings,
    }),
    [onOpenModelSettings],
  )
  const navs = useMemo(() => [createFileNav(onOpenPath)], [onOpenPath])

  const applyStarter = (promptText: string) => {
    setDraftPreset((prev) => ({ text: promptText, nonce: (prev?.nonce ?? 0) + 1 }))
    requestAnimationFrame(() => {
      stageRef.current?.querySelector<HTMLTextAreaElement>('.ai-v3-textarea')?.focus()
    })
  }

  if (isCompanion) {
    return (
      <div className="kb-ask-companion">
        <AiV3RuntimePanel
          lang={lang}
          navs={navs}
          onOpenModelSettings={modelBridge.openModelSettings}
          renderModelPicker={() => <AiModelPicker bridge={modelBridge} lang={lang} />}
        />
      </div>
    )
  }

  const sourceCount = sources?.length ?? 0

  return (
    <div className="kb-ask kb-studio">
      <div className="kb-studio-layout">

        <aside className="kb-studio-rail" aria-label={t('askTitle')}>
        <div className="kb-rail-header">
          <div className="kb-rail-identity">
            <span className="kb-rail-emblem" aria-hidden="true">
              <BookOpen size={18} strokeWidth={1.75} />
            </span>
            <div className="kb-rail-title-group">
              <h2 className="kb-rail-title">{t('askTitle')}</h2>
              <p className="kb-rail-sub">
                {isZh ? '星标资料跨文档检索与引用溯源' : 'Cross-file search with source citations'}
              </p>
            </div>
          </div>
          <button
            type="button"
            className={`kb-ask-pill-btn is-icon-only${refreshing ? ' is-spinning' : ''}`}
            title={t('setMcpLogRefresh')}
            aria-label={t('setMcpLogRefresh')}
            onClick={() => void loadSources()}
          >
            <RefreshCw size={14} strokeWidth={1.75} aria-hidden="true" />
          </button>
        </div>

        <div className="kb-rail-stats">
          <div className="kb-rail-stat-pill">
            <Star size={13} strokeWidth={1.75} aria-hidden="true" />
            <span>
              {isZh ? `已接入 ${sourceCount} 份星标资料` : `${sourceCount} starred sources`}
            </span>
          </div>
          <button type="button" className="kb-rail-link-btn" onClick={onGoToRecents}>
            <span>{isZh ? '+ 添加资料' : '+ Add files'}</span>
          </button>
        </div>

        {sourceError && (
          <p className="kb-ask-error" role="alert">
            {sourceError}
          </p>
        )}

        <div className="kb-rail-body">
          {sourceCount > 0 && sources ? (
            <section className="kb-rail-section" aria-label={isZh ? '已收藏资料' : 'Starred files'}>
              <div className="kb-rail-section-label">
                {isZh ? '当前问答范围' : 'Active knowledge scope'}
              </div>
              <ul className="kb-rail-file-list">
                {sources.map((file) => (
                  <li key={file.path}>
                    <button
                      type="button"
                      className="kb-rail-file-card"
                      onClick={() => onOpenPath(file.path)}
                      title={file.path}
                    >
                      <span className="kb-rail-file-badge">
                        <FileBadge ext={extOf(file.name)} size={20} />
                      </span>
                      <span className="kb-rail-file-meta">
                        <span className="kb-rail-file-name">{file.name}</span>
                        <span className="kb-rail-file-folder">{file.folder}</span>
                      </span>
                      <ArrowUpRight
                        size={14}
                        strokeWidth={1.75}
                        className="kb-rail-file-arrow"
                        aria-hidden="true"
                      />
                    </button>
                  </li>
                ))}
              </ul>
            </section>
          ) : (
            <section className="kb-rail-section" aria-label={isZh ? '使用引导' : 'How it works'}>
              <div className="kb-rail-section-label">
                {isZh ? '三步开启专属知识库' : 'Get started in 3 steps'}
              </div>
              <div className="kb-ask-steps is-rail">
                <div className="kb-ask-step">
                  <span className="kb-ask-step-num">1</span>
                  <div>
                    <b>{t('askStep1Title')}</b>
                    <span>{t('askStep1Desc')}</span>
                  </div>
                </div>
                <div className="kb-ask-step">
                  <span className="kb-ask-step-num">2</span>
                  <div>
                    <b>{t('askStep2Title')}</b>
                    <span>{t('askStep2Desc')}</span>
                  </div>
                </div>
                <div className="kb-ask-step">
                  <span className="kb-ask-step-num">3</span>
                  <div>
                    <b>{t('askStep3Title')}</b>
                    <span>{t('askStep3Desc')}</span>
                  </div>
                </div>
              </div>
              <button type="button" className="kb-rail-primary-cta" onClick={onGoToRecents}>
                <Star size={14} strokeWidth={1.75} aria-hidden="true" />
                <span>{t('askCtaRecents')}</span>
              </button>
            </section>
          )}

          <section className="kb-rail-section" aria-label={isZh ? '常用分析模板' : 'Research starters'}>
            <div className="kb-rail-section-label">
              {isZh ? '常用研究模板' : 'Research templates'}
            </div>
            <div className="kb-rail-starters">
              {RESEARCH_STARTERS.map((item) => (
                <button
                  key={item.id}
                  type="button"
                  className="kb-rail-starter-btn"
                  onClick={() => applyStarter(isZh ? item.promptZh : item.promptEn)}
                >
                  <span className="kb-rail-starter-icon">
                    <StarterIcon kind={item.icon} />
                  </span>
                  <span className="kb-rail-starter-label">
                    {isZh ? item.labelZh : item.labelEn}
                  </span>
                  <ArrowUpRight
                    size={13}
                    strokeWidth={1.75}
                    className="kb-rail-starter-arrow"
                    aria-hidden="true"
                  />
                </button>
              ))}
            </div>
          </section>
        </div>
      </aside>


      <div className="kb-studio-main" ref={stageRef}>
        <AiV3RuntimePanel
          lang={lang}
          navs={navs}
          presetPrompt={draftPreset?.text}
          presetKey={draftPreset?.nonce}
          autoRun={false}
          onOpenModelSettings={modelBridge.openModelSettings}
          renderModelPicker={() => <AiModelPicker bridge={modelBridge} lang={lang} />}
        />
      </div>
      </div>
    </div>
  )
}
