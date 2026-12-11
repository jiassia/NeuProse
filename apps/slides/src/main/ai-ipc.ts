import { loadElectronAiSettings, loadElectronAiSettingsAsync, updateElectronAiSettings } from '../../../../packages/electron-utils/src/ai-settings-main'
import { registerRetiredAgentIpc } from '@neuprose/electron-utils'

import { app, ipcMain, nativeImage, net, webContents } from 'electron'
import {
  appendFileSync,
  existsSync,
  readdirSync,
  readFileSync,
  renameSync,
  statSync,
} from 'node:fs'
import { randomUUID } from 'node:crypto'
import { open, rename, unlink } from 'node:fs/promises'
import { join } from 'node:path'
import {
  activeProvider,
  sanitizeAiSettings,
  setAiUserAgent,
  setRescueFetch,
  type AiSettings,
} from '@neuprose/ai-provider'
import { shutdownCodexAppServers } from '@neuprose/ai-provider/codex-app-server'
import {
  MAX_REMOTE_IMAGE_BYTES,
  fetchRemoteImage,
  readBodyCapped,
  writeJsonAtomic,
} from '@neuprose/electron-utils'
import {
  webSearchTool,
  imageSearchTool,
  generateImageTool,
  analyzeMediaTool,
  documentMediaRoots,
} from '@neuprose/ai-search'
import { addPicture, editPictureSrcRect, replacePictureBytes } from '@neuprose/pptx-engine'
import { rasterImageExt } from './media-mime'
import { matchesElementRef } from '@neuprose/pptx-engine/identity'
import { coverCropFractions } from '@neuprose/pipelines/slides'
import type { AiRunFailure } from '../shared/ipc'
import { EMU_PER_PX_96 } from '@neuprose/pptx-render'
import { tm } from './i18n-main'
import { pushHistory, rebuildSlide, scheduleHistoryNotify, sessions } from './session-state'

const AI_SETTINGS_PATH = () => join(app.getPath('userData'), 'ai-settings.json')

function slidesMediaRoots(wcId: number): string[] {
  return documentMediaRoots(sessions.get(wcId)?.path, join(app.getPath('temp'), 'neuprose-pasted'))
}

function readJson<T>(path: string, fallback: T): T {
  try {
    if (existsSync(path)) return JSON.parse(readFileSync(path, 'utf-8')) as T
  } catch {

  }
  return fallback
}

const AI_RUN_FAILURES_PATH = () => join(app.getPath('userData'), 'ai-run-failures.jsonl')

const RUN_FAILURE_TEXT_MAX = 20_000

const RUN_FAILURES_MAX_BYTES = 2_000_000

function appendRunFailure(entry: AiRunFailure): void {
  const path = AI_RUN_FAILURES_PATH()
  try {
    if (existsSync(path) && statSync(path).size > RUN_FAILURES_MAX_BYTES) {
      renameSync(path, `${path}.1`)
    }
    const record = {
      ts: new Date().toISOString(),
      ...entry,
      instruction: entry.instruction.slice(0, RUN_FAILURE_TEXT_MAX),
      streamed: entry.streamed.slice(0, RUN_FAILURE_TEXT_MAX),
      streamedChars: entry.streamed.length,
    }
    appendFileSync(path, JSON.stringify(record) + '\n', 'utf-8')
  } catch {

  }
}

export function registerAiIpc(): void {
  app.once('will-quit', shutdownCodexAppServers)

  setRescueFetch((url, init) => net.fetch(url, init))
  setAiUserAgent(`Neuprose/${app.getVersion()}`)

  ipcMain.handle('ai:get-settings', async (): Promise<AiSettings> => {
    const settings = await loadElectronAiSettingsAsync(AI_SETTINGS_PATH())

    settings.provider = activeProvider(settings)
    return settings
  })

  ipcMain.handle('ai:set-settings', async (_event, settings: AiSettings) => {

    const sanitized = sanitizeAiSettings(settings)
    if (!sanitized) {
      console.warn('[ai] rejected invalid ai:set-settings payload')
      return
    }
    await updateElectronAiSettings(AI_SETTINGS_PATH(), () => sanitized)
    for (const wc of webContents.getAllWebContents())
      if (!wc.isDestroyed()) wc.send('ai:settings-changed')
  })

  ipcMain.handle('ai:log-run-failure', (_event, entry: AiRunFailure) => {
    appendRunFailure(entry)
  })

  registerRetiredAgentIpc(ipcMain)

  ipcMain.handle('ai:web-search', async (_event, query: string, maxResults?: number) => {
    try {
      return await webSearchTool(
        () => loadElectronAiSettings(AI_SETTINGS_PATH()),
        String(query),
        typeof maxResults === 'number' ? maxResults : 6,
      )
    } catch (err) {
      return { results: [], method: 'error', error: String(err) }
    }
  })

  ipcMain.handle('ai:image-search', async (_event, query: string, maxResults?: number) => {
    try {
      return await imageSearchTool(
        () => loadElectronAiSettings(AI_SETTINGS_PATH()),
        String(query),
        typeof maxResults === 'number' ? maxResults : 8,
      )
    } catch (err) {
      return { images: [], method: 'error', error: String(err) }
    }
  })
}

export function registerSlidesOnlyAiIpc(): void {

  ipcMain.handle(
    'ai:generate-image',
    async (
      event,
      op: {
        prompt: string
        referenceImageUrls?: string[]
        aspectRatio?: string
        transparentBackground?: boolean
      },
    ) => {
      return generateImageTool(
        () => loadElectronAiSettings(AI_SETTINGS_PATH()),
        {
          prompt: String(op.prompt),
          referenceImageUrls: Array.isArray(op.referenceImageUrls)
            ? op.referenceImageUrls.map(String)
            : undefined,
          aspectRatio: op.aspectRatio ? String(op.aspectRatio) : undefined,
          transparentBackground: op.transparentBackground === true,
        },
        {
          mediaRoots: slidesMediaRoots(event.sender.id),
        },
      )
    },
  )

  ipcMain.handle(
    'ai:analyze-media',
    async (event, op: { mediaUrls: string[]; requirements: string }) => {
      return analyzeMediaTool(
        () => loadElectronAiSettings(AI_SETTINGS_PATH()),
        {
          mediaUrls: (op.mediaUrls ?? []).map(String),
          requirements: String(op.requirements ?? ''),
        },
        {
          mediaRoots: slidesMediaRoots(event.sender.id),
        },
      )
    },
  )

  const attachmentImageBytes = (
    base64: string,
    ext: string,
  ): { buf: Buffer; ext: string } | null => {
    const buf = Buffer.from(String(base64), 'base64')
    if (!buf.length) return null
    const norm = String(ext)
      .toLowerCase()
      .replace(/^jpeg$/, 'jpg')
    if (norm === 'png' || norm === 'gif' || norm === 'jpg') return { buf, ext: norm }
    const img = nativeImage.createFromBuffer(buf)
    if (img.isEmpty()) return null
    return { buf: img.toPNG(), ext: 'png' }
  }

  ipcMain.handle(
    'ai:insert-image-url',
    async (
      e,
      op: {
        slideIndex: number
        url?: string

        base64?: string
        ext?: string
        xPx: number
        yPx: number
        wPx: number
        hPx: number
        fitWidthPx: number
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const slide = session.opened.deck.slides[op.slideIndex]
      if (!slide) return null
      try {
        let buf: Buffer
        let ext: string
        if (op.base64 != null) {
          const decoded = attachmentImageBytes(op.base64, op.ext ?? '')
          if (!decoded) return null
          ;({ buf, ext } = decoded)
        } else {

          const resp = await fetchRemoteImage(String(op.url))
          if (!resp || !resp.ok) return null
          buf = Buffer.from(await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES))

          const kind = rasterImageExt(buf)
          if (!kind) return null
          ext = kind
        }
        const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
        const scale = op.fitWidthPx / baseWidthPx
        const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
        pushHistory(session)
        const el = addPicture(session.opened, slide, {
          bytes: new Uint8Array(buf),
          ext,
          offset: {
            x: toEmu(op.xPx),
            y: toEmu(op.yPx),
            cx: Math.max(1, toEmu(op.wPx)),
            cy: Math.max(1, toEmu(op.hPx)),
          },
        })
        if (!el) {
          session.undoStack.pop()
          scheduleHistoryNotify(session)
          return null
        }

        const natural = nativeImage.createFromBuffer(buf).getSize()
        const crop = coverCropFractions(natural.width, natural.height, op.wPx, op.hPx)
        if (crop) editPictureSrcRect(slide, el.id, crop)
        session.fitWidthPx = op.fitWidthPx
        const rebuilt = rebuildSlide(session, op.slideIndex)
        return rebuilt ? { slide: rebuilt, sourceId: el.id } : null
      } catch {
        return null
      }
    },
  )

  ipcMain.handle(
    'ai:replace-picture-url',
    async (
      e,
      op: {
        slideIndex: number
        sourceId: string
        url?: string

        base64?: string
        ext?: string
        keepSrcRect?: boolean
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const slide = session.opened.deck.slides[op.slideIndex]
      if (!slide) return null

      const targetId =
        slide.elements.find((el) => matchesElementRef(el, String(op.sourceId)))?.id ??
        String(op.sourceId)
      try {
        let buf: Buffer
        let ext: string
        if (op.base64 != null) {
          const decoded = attachmentImageBytes(op.base64, op.ext ?? '')
          if (!decoded) return null
          ;({ buf, ext } = decoded)
        } else {
          const resp = await fetchRemoteImage(String(op.url))
          if (!resp || !resp.ok) return null
          buf = Buffer.from(await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES))
          const kind = rasterImageExt(buf)
          if (!kind) return null
          ext = kind
        }
        pushHistory(session)
        const ok = replacePictureBytes(
          session.opened,
          slide,
          targetId,
          new Uint8Array(buf),
          ext,
          op.keepSrcRect ? { keepSrcRect: true } : undefined,
        )
        if (!ok) {
          session.undoStack.pop()
          scheduleHistoryNotify(session)
          return null
        }

        if (!op.keepSrcRect) {
          const pic = slide.elements.find((el) => el.id === targetId && el.type === 'picture')
          const frame = pic?.transform?.offset
          if (frame) {
            const natural = nativeImage.createFromBuffer(buf).getSize()
            const crop = coverCropFractions(natural.width, natural.height, frame.cx, frame.cy)
            if (crop) editPictureSrcRect(slide, targetId, crop)
          }
        }
        return rebuildSlide(session, op.slideIndex)
      } catch {
        return null
      }
    },
  )

  ipcMain.handle(
    'ai:save-sidecar',
    async (
      event,
      data: { topic: string; styleSkill: string; createdAt: string },
    ): Promise<{ ok: boolean }> => {
      try {
        const session = sessions.get(event.sender.id)
        const draftPath = session?.path
        if (!draftPath || !/\.pptx$/i.test(draftPath)) return { ok: false }
        const sidecarPath = draftPath.replace(/\.pptx$/i, '.styleskill.json')
        const tmp = `${sidecarPath}.${randomUUID()}.tmp`
        const file = await open(tmp, 'wx', 0o600)
        try {
          try {
            await file.writeFile(JSON.stringify(data, null, 2), 'utf8')
            await file.sync()
          } finally { await file.close() }
          await rename(tmp, sidecarPath)
        } catch (error) {
          await unlink(tmp).catch(() => undefined)
          throw error
        }
        return { ok: true }
      } catch {
        return { ok: false }
      }
    },
  )

  const STYLE_TEMPLATES_DIR = () => join(app.getPath('userData'), 'style-templates')

  ipcMain.handle(
    'ai:save-style-template',
    async (
      _event,
      name: string,
      data: { topic: string; styleSkill: string; createdAt: string; layout?: unknown },
    ): Promise<{ ok: boolean; error?: string }> => {
      try {
        const dir = STYLE_TEMPLATES_DIR()

        const safeName = name.replace(/[/\\:*?"<>|]/g, '_').slice(0, 64)
        if (!safeName) return { ok: false, error: tm('errTplNameInvalid') }

        writeJsonAtomic(join(dir, `${safeName}.json`), { ...data, name: safeName })
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    'ai:list-style-templates',
    (): Array<{ name: string; topic: string; createdAt: string }> => {
      try {
        const dir = STYLE_TEMPLATES_DIR()
        if (!existsSync(dir)) return []
        const files = readdirSync(dir).filter((f) => f.endsWith('.json'))
        return files
          .map((f) => {
            try {
              const raw = readJson<{
                name?: string
                topic?: string
                createdAt?: string
                styleSkill?: string
              }>(join(dir, f), {})
              return {
                name: raw.name ?? f.replace(/\.json$/, ''),
                topic: raw.topic ?? '',
                createdAt: raw.createdAt ?? '',
              }
            } catch {
              return null
            }
          })
          .filter(Boolean) as Array<{ name: string; topic: string; createdAt: string }>
      } catch {
        return []
      }
    },
  )

  ipcMain.handle(
    'ai:load-style-template',
    (
      _event,
      name: string,
    ): { ok: boolean; styleSkill?: string; topic?: string; layout?: unknown; error?: string } => {
      try {
        const dir = STYLE_TEMPLATES_DIR()
        const safeName = name.replace(/[/\\:*?"<>|]/g, '_').slice(0, 64)
        const filePath = join(dir, `${safeName}.json`)
        if (!existsSync(filePath)) return { ok: false, error: tm('errTplMissing', { name }) }
        const raw = readJson<{ styleSkill?: string; topic?: string; layout?: unknown }>(
          filePath,
          {},
        )
        if (!raw.styleSkill) return { ok: false, error: tm('errTplNoSkill', { name }) }
        return {
          ok: true,
          styleSkill: raw.styleSkill,
          topic: raw.topic ?? '',
          ...(raw.layout !== undefined && raw.layout !== null ? { layout: raw.layout } : {}),
        }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )
}
