import { useEffect, useId, useState } from 'react'
import type { ResearchDemoGuidePages } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import './research-demo-guide.css'

export function ResearchDemoGuide({
  documentPath,
  currentSlide,
  onSelectSlide,
}: {
  documentPath: string
  currentSlide: number
  onSelectSlide: (index: number) => void
}) {
  const { t } = useI18n()
  const titleId = useId()
  const [pages, setPages] = useState<ResearchDemoGuidePages | null>(null)
  const [step, setStep] = useState<1 | 2>(1)
  const [dismissed, setDismissed] = useState(false)

  useEffect(() => {
    let active = true
    setPages(null)
    setStep(1)
    setDismissed(false)
    void window.slidesApi.getResearchDemoGuide().then((target) => {
      if (!active || !target) return
      setPages(target)
      onSelectSlide(target.evidenceSlide)
    }).catch(() => {})
    return () => { active = false }
  }, [documentPath, onSelectSlide])

  if (!pages || dismissed) return null
  const target = step === 1 ? pages.evidenceSlide : pages.editSlide
  return (
    <aside className="research-demo-guide" data-testid="research-demo-guide" aria-labelledby={titleId}>
      <div className="research-demo-guide-copy" aria-live="polite">
        <strong id={titleId} data-testid="research-demo-guide-title">
          {step === 1 ? t('appDemoEvidenceTitle') : t('appDemoEditTitle')}
        </strong>
        <span>{step === 1 ? t('appDemoEvidenceBody') : t('appDemoEditBody')}</span>
      </div>
      <div className="research-demo-guide-actions">
        {currentSlide !== target && (
          <button type="button" className="as-v2-btn" onClick={() => onSelectSlide(target)}>
            {t('appDemoGoToSlide')}
          </button>
        )}
        {step === 1 ? (
          <>
            <button type="button" className="as-v2-btn is-primary" data-testid="research-demo-next" onClick={() => {
              setStep(2)
              onSelectSlide(pages.editSlide)
            }}>
              {t('appDemoNext')}
            </button>
            <button type="button" className="as-v2-btn" onClick={() => setDismissed(true)}>{t('appDemoClose')}</button>
          </>
        ) : (
          <button type="button" className="as-v2-btn is-primary" data-testid="research-demo-done"
            onClick={() => setDismissed(true)}>{t('appDemoDone')}</button>
        )}
      </div>
    </aside>
  )
}
