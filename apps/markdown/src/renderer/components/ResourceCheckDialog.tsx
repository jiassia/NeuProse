import { useEffect, useState } from 'react'
import { ModalDialog } from '@neuprose/ui'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import { resourceStrings } from '../i18n/resource-strings'
import { checkMarkdownResources, type ResourceIssue, type ResourceReport } from '../markdown/resource-check'

export function ResourceCheckDialog({ editor, source, onClose, onLocate }: {
  editor: Editor; source: string; onClose(): void; onLocate(issue: ResourceIssue): void
}) {
  const { lang, t } = useI18n(), labels = resourceStrings[lang]
  const [report, setReport] = useState<ResourceReport>()
  const [limit, setLimit] = useState(40)
  useEffect(() => {
    let active = true
    setReport(undefined)
    void checkMarkdownResources(editor, source, paths => window.markdownApi.checkResourcePaths(paths))
      .then(result => { if (active) setReport(result) })
      .catch(() => { if (active) setReport({ issues: [], checked: 0, partial: true }) })
    return () => { active = false }
  }, [editor, source])
  return <ModalDialog size="md" title={labels.check} showCloseButton closeLabel={t('closeEsc')} onClose={onClose}>
    <div className="md-resource-audit">
      <p role="status">{report ? labels.checked + ' · ' + report.checked : labels.busy}</p>
      {report?.partial && <p>{labels.partial}</p>}
      {report?.issues.slice(0, limit).map((issue, index) =>
        <button type="button" key={index} className="as-v2-btn" onClick={() => onLocate(issue)}>
          {labels[issue.status]} · {issue.target}
        </button>)}
      {report && report.issues.length > limit &&
        <button type="button" className="as-v2-btn" aria-label={t('ribbonMoreActions')} onClick={() => setLimit(n => n + 40)}>… ({report.issues.length - limit})</button>}
    </div>
  </ModalDialog>
}
