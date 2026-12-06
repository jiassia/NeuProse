import { useEffect, useState } from 'react'
import type { TabFailure } from '../../shared/tabs-api'
import { tabRecoveryLabels } from './i18n/strings-tab-recovery'
import { useI18n } from './locale'

/**
 * Shown in place of an editor tab whose view crashed, failed to load, or has not produced a DOM
 * yet. The main process hides the broken view, so without this the user sees an empty window.
 */
export function TabRecoveryPanel({ tabId, failure }: { tabId: string; failure: TabFailure }) {
  const { lang } = useI18n()
  const labels = tabRecoveryLabels[lang]
  const [busy, setBusy] = useState(false)
  useEffect(() => setBusy(false), [tabId, failure])
  const title =
    failure === 'crashed' ? labels.crashed : failure === 'load-failed' ? labels.loadFailed : labels.stalled
  return (
    <div className="tab-recovery" role="alert" data-testid="tab-recovery" data-failure={failure}>
      <div className="tab-recovery-card">
        <h2 className="tab-recovery-title">{title}</h2>
        <p className="tab-recovery-hint">
          {failure === 'stalled' ? labels.stalledHint : labels.hint}
        </p>
        <div className="tab-recovery-actions">
          <button
            type="button"
            className="tab-recovery-btn tab-recovery-btn-primary"
            disabled={busy}
            onClick={() => {
              setBusy(true)
              void window.aiOfficeTabs.reloadFailed(tabId).finally(() => setBusy(false))
            }}
          >
            {labels.reload}
          </button>
          <button
            type="button"
            className="tab-recovery-btn"
            onClick={() => void window.aiOfficeTabs.close(tabId)}
          >
            {labels.close}
          </button>
        </div>
      </div>
    </div>
  )
}
