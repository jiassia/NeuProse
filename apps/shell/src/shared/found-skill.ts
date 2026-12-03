import type { SkillRelevance } from '@neuprose/agent-core'

export interface FoundSkill {

  name: string
  description: string

  path: string

  relevance: SkillRelevance
}
