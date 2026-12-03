import { app, ipcMain } from 'electron'
import { readSkillBody, usableSkills } from './imported-skills'

const MAX_STD_CHARS = 32_000

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

function clip(text: string): string {
  return text.length > MAX_STD_CHARS
    ? `${text.slice(0, MAX_STD_CHARS)}…(+${text.length - MAX_STD_CHARS} chars)`
    : text
}

export function registerUserSkillsIpc(): void {
  ipcMain.handle('ai:skills-list', async (): Promise<UserSkillEntry[]> => {
    const skills = await usableSkills(app.getPath('userData'))
    return skills.map(({ name, description, relevance }) => ({
      name,
      description,
      relevant: relevance.relevant,
    }))
  })

  ipcMain.handle('ai:skill-text', async (_e, name: unknown): Promise<string> => {
    if (typeof name !== 'string' || name.trim() === '') {
      throw new Error('a skill name is required')
    }
    const skills = await usableSkills(app.getPath('userData'))
    const skill = skills.find((s) => s.name === name)
    if (!skill) throw new Error(`no installed skill named "${name}"`)
    return clip(readSkillBody(skill.path))
  })
}
