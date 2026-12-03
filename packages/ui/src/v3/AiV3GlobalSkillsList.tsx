import React, { useEffect, useState, useMemo } from 'react'
import { X } from 'lucide-react'
import type { DocumentKind, SkillCatalogItem, SkillPreflightResult } from './types'

export interface AiV3GlobalSkillsListProps {

  readonly currentDocumentKind?: DocumentKind | 'workspace' | undefined

  readonly catalog: readonly SkillCatalogItem[]

  readonly attachedSkillIds: readonly string[]

  readonly onToggleSkill: (skillId: string) => void

  readonly preflight?: SkillPreflightResult | null | undefined

  readonly onClose: () => void
  readonly onSearch?: ((query: string) => void) | undefined
}

const PREFLIGHT_STATUS_MAP: Record<string, { readonly label: string; readonly className: string }> =
  {
    ready: { label: '预检通过 (就绪)', className: 'ready' },
    partial: { label: '部分能力受限 (有缺口)', className: 'partial' },
    blocked: { label: '无法在此文档执行 (已阻塞)', className: 'blocked' },
    unknown: { label: '能力未声明 (需运行时探测)', className: 'unknown' },
  }

export function AiV3GlobalSkillsList({
  currentDocumentKind,
  catalog,
  attachedSkillIds,
  onToggleSkill,
  preflight,
  onClose,
  onSearch,
}: AiV3GlobalSkillsListProps): React.JSX.Element {
  const [searchQuery, setSearchQuery] = useState('')
  const [tagFilter, setTagFilter] = useState<string>('all')

  useEffect(() => {
    const previousFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        onClose()
      }
    }
    document.addEventListener('keydown', onKeyDown)
    return () => {
      document.removeEventListener('keydown', onKeyDown)
      previousFocus?.focus()
    }
  }, [onClose])

  const allTags = useMemo(() => {
    const set = new Set<string>()
    catalog.forEach((item) => item.tags?.forEach((t) => set.add(t)))
    return Array.from(set)
  }, [catalog])

  const sortedAndFilteredSkills = useMemo(() => {
    let list = [...catalog]

    if (tagFilter !== 'all') {
      list = list.filter((s) => s.tags?.includes(tagFilter))
    }

    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase()
      list = list.filter(
        (s) =>
          s.name.toLowerCase().includes(q) ||
          s.description.toLowerCase().includes(q) ||
          s.source.toLowerCase().includes(q),
      )
    }

    list.sort((a, b) => {
      const aRec =
        currentDocumentKind && currentDocumentKind !== 'workspace' && a.recommendedModules?.includes(currentDocumentKind) ? 1 : 0
      const bRec =
        currentDocumentKind && currentDocumentKind !== 'workspace' && b.recommendedModules?.includes(currentDocumentKind) ? 1 : 0
      if (aRec !== bRec) return bRec - aRec
      return a.name.localeCompare(b.name)
    })

    return list
  }, [catalog, tagFilter, searchQuery, currentDocumentKind])

  return (
    <div
      className="ai-v3-skills-modal-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label="全局 Skills 目录"
      onClick={onClose}
    >
      <div className="ai-v3-skills-modal" onClick={(e) => e.stopPropagation()}>

        <div className="ai-v3-modal-header">
          <div>
            <h3 className="ai-v3-modal-title">全局 Skills 目录</h3>
            <div style={{ fontSize: 'var(--as-text-caption)', color: 'var(--text-muted)' }}>
              全模块通用 · 按需加载 · Agent 智能选用
            </div>
          </div>
          <button
            type="button"
            className="ai-v3-icon-btn"
            onClick={onClose}
            aria-label="关闭全局技能目录"
            style={{ width: '32px', padding: 0 }}
          >
            <X size={15} strokeWidth={1.75} aria-hidden />
          </button>
        </div>


        {preflight && (
          <div className={`ai-v3-preflight-card ${preflight.status}`}>
            <div style={{ fontWeight: 600 }}>
              {PREFLIGHT_STATUS_MAP[preflight.status]?.label ?? '能力预检'}
            </div>
            <div>{preflight.userNotice}</div>


            {preflight.gaps && preflight.gaps.length > 0 && (
              <ul className="ai-v3-gap-list">
                {preflight.gaps.map((gap, idx) => (
                  <li key={idx}>
                    <strong>缺少能力:</strong> {gap.missingCapabilities.join(', ')} (
                    {gap.explanation})
                  </li>
                ))}
              </ul>
            )}


            {preflight.alternatives && preflight.alternatives.length > 0 && (
              <div style={{ marginTop: '4px', fontSize: 'var(--as-text-caption)' }}>
                <span style={{ fontWeight: 600 }}>建议替代方式: </span>
                {preflight.alternatives.map((alt, i) => (
                  <span key={i} style={{ textDecoration: 'underline', marginRight: '6px' }}>
                    {alt.label}
                  </span>
                ))}
              </div>
            )}
          </div>
        )}


        <div className="ai-v3-skills-search-bar">
          <input
            type="text"
            className="ai-v3-search-input"
            placeholder="搜索技能名称、描述或来源..."
            value={searchQuery}
            maxLength={200}
            onChange={(e) => {
              setSearchQuery(e.target.value)
              onSearch?.(e.target.value)
            }}
            autoFocus
          />
          {allTags.length > 0 && (
            <select
              value={tagFilter}
              onChange={(e) => setTagFilter(e.target.value)}
              className="ai-v3-search-input"
              style={{ width: 'auto' }}
            >
              <option value="all">全部分类</option>
              {allTags.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
          )}
        </div>


        <div className="ai-v3-skills-catalog-list">
          {sortedAndFilteredSkills.length === 0 ? (
            <div style={{ textAlign: 'center', padding: '24px', color: 'var(--text-muted)' }}>
              未搜索到匹配的技能
            </div>
          ) : (
            sortedAndFilteredSkills.map((skill) => {
              const isAttached = attachedSkillIds.includes(skill.skillId)
              const isRecommended =
                currentDocumentKind &&
                currentDocumentKind !== 'workspace' &&
                skill.recommendedModules?.includes(currentDocumentKind)

              return (
                <div
                  key={skill.skillId}
                  className={`ai-v3-skill-card${isAttached ? ' selected' : ''}`}
                >
                  <div className="ai-v3-skill-card-top">
                    <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                      <input
                        type="checkbox"
                        checked={isAttached}
                        disabled={!skill.enabled}
                        onChange={() => onToggleSkill(skill.skillId)}
                        id={`skill-${skill.skillId}`}
                      />
                      <label
                        htmlFor={`skill-${skill.skillId}`}
                        className="ai-v3-skill-name"
                        style={{ cursor: 'pointer' }}
                      >
                        {skill.name}
                      </label>
                      <span style={{ fontSize: 'var(--as-text-caption)', color: 'var(--text-muted)' }}>
                        {skill.version ? 'v' + skill.version : '版本未提供'}
                      </span>
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                      {isRecommended && <span className="ai-v3-skill-recom">当前推荐</span>}
                      <span
                        style={{
                          fontSize: 'var(--as-text-caption)',
                          padding: '1px 4px',
                          borderRadius: 'var(--as-radius-compact)',
                          background: 'var(--surface-subtle)',
                          color: 'var(--text-muted)',
                        }}
                      >
                        {skill.trustMode === 'trusted'
                          ? '受信'
                          : skill.trustMode === 'sandboxed'
                            ? '已隔离'
                            : skill.trustMode === 'untrusted'
                              ? '未受信'
                              : '信任状态未提供'}
                      </span>
                    </div>
                  </div>

                  <div className="ai-v3-skill-desc">{skill.description}</div>

                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      fontSize: 'var(--as-text-caption)',
                      color: 'var(--text-muted)',
                      marginTop: '2px',
                    }}
                  >
                    <span>来源: {skill.source}</span>
                    {skill.recommendedModules && skill.recommendedModules.length > 0 && (
                      <span>适用参考: {skill.recommendedModules.join(', ')}</span>
                    )}
                  </div>
                </div>
              )
            })
          )}
        </div>


        <div
          style={{
            padding: '10px 16px',
            borderTop: '1px solid var(--border-subtle)',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            background: 'var(--surface-subtle)',
          }}
        >
          <span style={{ fontSize: 'var(--as-text-caption)', color: 'var(--text-muted)' }}>
            已附加 {attachedSkillIds.length} 项技能
          </span>
          <button type="button" className="ai-v3-icon-btn primary" onClick={onClose}>
            完成
          </button>
        </div>
      </div>
    </div>
  )
}
