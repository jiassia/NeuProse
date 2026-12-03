import { app, dialog, ipcMain, type BrowserWindow, type IpcMainInvokeEvent } from 'electron'
import {
  importSkillDir,
  importSkillMd,
  importSkillZip,
  isKnownSkillPath,
  readSkillBody,
  removeSkill,
  skillsRoot,
  usableSkills,
} from './imported-skills'
import { INTEGRATIONS_CHANNELS } from '../shared/integrations-api'
import type { FoundSkill } from '../shared/found-skill'

export interface IntegrationsDeps {
  authorizeSender: (event: IpcMainInvokeEvent) => boolean

  window: () => BrowserWindow | null
}

export function registerIntegrationsIpc(deps: IntegrationsDeps): void {
  const authorize = (event: IpcMainInvokeEvent) => {
    if (
      !event?.sender ||
      event.sender.isDestroyed() ||
      !event.senderFrame ||
      event.senderFrame !== event.sender.mainFrame ||
      !deps.authorizeSender(event)
    )
      throw new Error('INTEGRATIONS_SENDER_DENIED')
  }
  const handle = (channel: string, listener: Parameters<typeof ipcMain.handle>[1]) => {
    ipcMain.handle(channel, (event, ...args) => {
      authorize(event)
      return listener(event, ...args)
    })
  }
  handle(INTEGRATIONS_CHANNELS.listSkills, async (): Promise<FoundSkill[]> =>
    usableSkills(app.getPath('userData')),
  )

  handle(INTEGRATIONS_CHANNELS.removeSkill, (_e, name: string): void => {
    removeSkill(name, app.getPath('userData'))
  })

  handle(INTEGRATIONS_CHANNELS.skillBody, (_e, path: string): string => {

    if (!isKnownSkillPath(path, skillsRoot(app.getPath('userData')))) {
      throw new Error('unknown skill')
    }
    return readSkillBody(path)
  })

  const pick = async (
    opts: Electron.OpenDialogOptions,
    event: IpcMainInvokeEvent,
  ): Promise<string | null> => {
    const win = deps.window()
    const r = await (win ? dialog.showOpenDialog(win, opts) : dialog.showOpenDialog(opts))
    authorize(event)
    return r.canceled ? null : (r.filePaths[0] ?? null)
  }

  handle(
    INTEGRATIONS_CHANNELS.importSkillFolder,
    async (event, title: string): Promise<FoundSkill | null> => {
      const dir = await pick({ title: String(title ?? ''), properties: ['openDirectory'] }, event)
      return dir ? importSkillDir(dir, app.getPath('userData')) : null
    },
  )

  handle(
    INTEGRATIONS_CHANNELS.importSkillZip,
    async (event, title: string): Promise<FoundSkill | null> => {
      const file = await pick(
        {
          title: String(title ?? ''),
          properties: ['openFile'],
          filters: [{ name: 'Skill package', extensions: ['zip', 'md'] }],
        },
        event,
      )
      if (!file) return null
      return /\.md$/i.test(file)
        ? importSkillMd(file, app.getPath('userData'))
        : importSkillZip(file, app.getPath('userData'), () => authorize(event))
    },
  )
}
