import { createAttachmentsSkill, type AgentSkill } from '@neuprose/agent-core'
import type { AttachmentMeta } from '../../shared/ipc'
import { t } from '../i18n/locale'

export function createFilesSkill(getAttachments: () => AttachmentMeta[]): AgentSkill {
  return createAttachmentsSkill({
    list: getAttachments,
    read: async (path, offset, maxChars) => {
      const result = await window.desktop.readAttachment(path, offset, maxChars)
      if (!result.ok) throw new Error(result.error ?? 'read failed')
      return {
        text: result.text ?? '',
        totalChars: result.totalChars ?? 0,
        offset: result.offset ?? 0,
      }
    },
    labels: {
      read: (name) => t('aiSumReadAttachmentName', { name }),
      image: (name) => t('aiSumImageAttachment', { name }),
      invalid: t('aiSumReadAttachment'),
    },
  })
}
