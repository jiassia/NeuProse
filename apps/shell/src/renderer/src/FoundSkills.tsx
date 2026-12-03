import { useCallback, useEffect, useState } from 'react'
import { InsetGroup, InsetRow, ModalDialog, V2Icon } from '@neuprose/ui'
import type { TFunc } from './locale'
import type { FoundSkill } from '../../shared/found-skill'

const api = () => window.aiOfficeIntegrations

type Notice = { kind: 'done' | 'removed'; name: string } | { kind: 'failed'; reason: string }

export function FoundSkills({ t }: { t: TFunc }) {
  const [skills, setSkills] = useState<FoundSkill[] | null>(null)
  const [busy, setBusy] = useState(false)
  const [notice, setNotice] = useState<Notice | null>(null)
  const [inspecting, setInspecting] = useState<{ skill: FoundSkill; body: string | null } | null>(
    null,
  )

  const load = useCallback(async () => {

    const found = await api()?.listSkills?.()
    if (found) setSkills(found)
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  const doImport = async (run: (() => Promise<FoundSkill | null>) | undefined) => {
    if (busy || !run) return
    setBusy(true)
    try {
      const skill = await run()
      if (!skill) return
      setNotice({ kind: 'done', name: skill.name })
      await load()
    } catch (e) {
      setNotice({ kind: 'failed', reason: e instanceof Error ? e.message : String(e) })
    } finally {
      setBusy(false)
    }
  }

  const doRemove = async (skill: FoundSkill) => {
    if (busy || !window.confirm(t('intgSkillsRemoveConfirm', { name: skill.name }))) return
    setBusy(true)
    try {
      await api()?.removeSkill?.(skill.name)
      setNotice({ kind: 'removed', name: skill.name })
      await load()
    } catch (e) {
      setNotice({ kind: 'failed', reason: e instanceof Error ? e.message : String(e) })
    } finally {
      setBusy(false)
    }
  }

  const openSkillModal = async (skill: FoundSkill) => {
    setInspecting({ skill, body: null })
    try {
      const body = (await api()?.skillBody?.(skill.path)) ?? ''
      setInspecting((cur) => (cur?.skill.path === skill.path ? { skill, body } : cur))
    } catch {
      setInspecting((cur) => (cur?.skill.path === skill.path ? { skill, body: '' } : cur))
    }
  }

  if (!skills) return null

  return (
    <section className="as-v2-inset-section">
      <div className="as-v2-inset-section-head set-intg-head">
        <h3 className="as-v2-inset-section-title">{t('intgSkillsMine')}</h3>
        <div className="set-intg-actions">
          <button
            type="button"
            className="as-v2-btn as-v2-btn--sm set-btn"
            disabled={busy}
            onClick={() =>
              void doImport(
                () =>
                  api()?.importSkillZip?.(t('intgSkillsImportZipTitle')) ?? Promise.resolve(null),
              )
            }
          >
            <V2Icon name="import" size={14} />
            <span>{t('intgSkillsImportZip')}</span>
          </button>
          <button
            type="button"
            className="as-v2-btn as-v2-btn--sm set-btn"
            disabled={busy}
            onClick={() =>
              void doImport(
                () =>
                  api()?.importSkillFolder?.(t('intgSkillsImportFolderTitle')) ??
                  Promise.resolve(null),
              )
            }
          >
            <V2Icon name="folder-plus" size={14} />
            <span>{t('intgSkillsImportFolder')}</span>
          </button>
        </div>
      </div>

      {notice && (
        <div
          className={
            notice.kind === 'failed'
              ? 'as-v2-error-strip set-intg-warn'
              : 'set-intg-notice'
          }
          role={notice.kind === 'failed' ? 'alert' : 'status'}
        >
          <V2Icon name={notice.kind === 'failed' ? 'warning' : 'success'} size={15} />
          <span>
            {notice.kind === 'failed'
              ? t('intgSkillsImportFailed', { reason: notice.reason })
              : notice.kind === 'done'
                ? t('intgSkillsImportDone', { name: notice.name })
                : t('intgSkillsRemoved', { name: notice.name })}
          </span>
        </div>
      )}

      <InsetGroup>
        {skills.length === 0 ? (
          <div className="as-v2-empty">
            <V2Icon name="skill" size={24} />
            <span>{t('intgSkillsEmpty')}</span>
          </div>
        ) : (
          skills.map((skill) => (
            <SkillRow
              key={skill.path}
              t={t}
              skill={skill}
              onInspect={() => void openSkillModal(skill)}
              action={
                <button
                  type="button"
                  className="as-v2-btn as-v2-btn--sm is-danger-subtle set-btn"
                  disabled={busy}
                  onClick={() => void doRemove(skill)}
                >
                  {t('intgSkillsRemove')}
                </button>
              }
            />
          ))
        )}
      </InsetGroup>

      <p className="as-v2-inset-footer">{t('intgSkillsDesc')}</p>

      {inspecting && (
        <ModalDialog
          open
          size="lg"
          title={inspecting.skill.name}
          description={inspecting.skill.description}
          showCloseButton
          closeLabel={t('setCloseSettings')}
          onClose={() => setInspecting(null)}
          footer={
            <button
              type="button"
              className="as-v2-btn is-primary"
              onClick={() => setInspecting(null)}
            >
              {t('intgConfirm')}
            </button>
          }
        >
          <pre className="set-code set-code-block set-skill-modal-body">
            <code>{inspecting.body ?? t('intgLoading')}</code>
          </pre>
        </ModalDialog>
      )}
    </section>
  )
}

function SkillRow({
  t,
  skill,
  onInspect,
  action,
}: {
  t: TFunc
  skill: FoundSkill
  onInspect: () => void
  action?: React.ReactNode
}) {
  const [body, setBody] = useState<string | null>(null)
  const [reading, setReading] = useState(false)

  const show = async () => {
    if (body !== null || reading) return
    setReading(true)
    try {
      setBody((await api()?.skillBody?.(skill.path)) ?? '')
    } catch {
      setBody('')
    } finally {
      setReading(false)
    }
  }

  return (
    <div className="set-intg-row set-intg-skill">
      <InsetRow
        className="set-field"
        icon="skill"
        label={<span className="set-field-label">{skill.name}</span>}
        description={skill.description}
        control={
          <div className="set-intg-actions">
            <button
              type="button"
              className="as-v2-btn as-v2-btn--sm is-ghost set-icon-only-btn"
              aria-label={t('intgSkillsRead')}
              data-tip={t('intgSkillsRead')}
              aria-haspopup="dialog"
              onClick={onInspect}
            >
              <V2Icon name="eye" size={15} />
            </button>
            {action}
          </div>
        }
      />
      <details
        className="set-skill-inline-details"
        onToggle={(e) => {
          if ((e.currentTarget as HTMLDetailsElement).open) void show()
        }}
      >
        <summary className="set-disclosure-summary">
          <V2Icon name="chevron-right" size={12} className="set-disclosure-chevron" />
          <span>{t('intgSkillsRead')}</span>
        </summary>
        {body === null ? null : (
          <pre className="set-intg-code set-intg-code-block">
            <code>{body}</code>
          </pre>
        )}
      </details>
    </div>
  )
}
