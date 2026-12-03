import type { FoundSkill } from './found-skill'

export interface IntegrationsApi {

  listSkills(): Promise<FoundSkill[]>

  skillBody(path: string): Promise<string>

  importSkillFolder(title: string): Promise<FoundSkill | null>

  importSkillZip(title: string): Promise<FoundSkill | null>

  removeSkill(name: string): Promise<void>
}

export const INTEGRATIONS_CHANNELS = {
  listSkills: 'integrations:list-skills',
  skillBody: 'integrations:skill-body',
  importSkillFolder: 'integrations:import-skill-folder',
  importSkillZip: 'integrations:import-skill-zip',
  removeSkill: 'integrations:remove-skill',
} as const
