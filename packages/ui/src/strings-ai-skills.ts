import type { Lang } from '@neuprose/i18n'

export interface AiSkillsLabels {

  addTitle: string
  addFile: string
  skills: string
  searchPlaceholder: string

  noSkills: string

  noMatch: string

  manage: string
  back: string
  removeTitle: string

  attachedTitle: string
}

export const AI_SKILLS_LABELS: Record<Lang, AiSkillsLabels> = {
  zh: {
    addTitle: '添加',
    addFile: '添加文件',
    skills: '技能',
    searchPlaceholder: '搜索技能',
    noSkills: '还没有安装技能',
    noMatch: '没有匹配的技能',
    manage: '管理技能',
    back: '返回',
    removeTitle: '移除技能',
    attachedTitle: '本条消息附带的技能',
  },
  en: {
    addTitle: 'Add',
    addFile: 'Add file',
    skills: 'Skills',
    searchPlaceholder: 'Search skills',
    noSkills: 'No skills installed yet',
    noMatch: 'No matching skills',
    manage: 'Manage skills',
    back: 'Back',
    removeTitle: 'Remove skill',
    attachedTitle: 'Skills attached to this message',
  },
  'zh-TW': {
    addTitle: '新增',
    addFile: '新增檔案',
    skills: '技能',
    searchPlaceholder: '搜尋技能',
    noSkills: '尚未安裝技能',
    noMatch: '沒有符合的技能',
    manage: '管理技能',
    back: '返回',
    removeTitle: '移除技能',
    attachedTitle: '此訊息附帶的技能',
  },
}
