import type { Lang } from '@neuprose/i18n'

const approvalLabels = {
  zh: {
    heading: '请确认这些文件在本次任务中的用途。',
    main: '主稿',
    reference: '参考资料',
  },
  'zh-TW': {
    heading: '請確認這些檔案在本次任務中的用途。',
    main: '主稿',
    reference: '參考資料',
  },
  en: {
    heading: 'Confirm how these files should be used in this task.',
    main: 'Main manuscript',
    reference: 'Reference',
  },
} satisfies Record<Lang, { heading: string; main: string; reference: string }>

export function researchRoleApprovalPrompt(
  language: Lang,
  proposal: { mainManuscript: string | null; references: readonly string[] },
): string {
  const labels = approvalLabels[language]
  return [
    labels.heading,
    ...(proposal.mainManuscript ? [labels.main + ' — ' + JSON.stringify(proposal.mainManuscript)] : []),
    ...proposal.references.map((path) => labels.reference + ' — ' + JSON.stringify(path)),
  ].join('\n')
}
