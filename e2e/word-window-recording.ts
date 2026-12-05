import type { Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { execFileSync } from 'node:child_process'

export async function recordWordWindow(
  page: Page | (() => Page),
  dir: string,
  filename = 'NeuProse-实际排版.mp4',
) {
  const frameDir = await mkdtemp(join(tmpdir(), 'neuprose-report-frames-'))
  const frames: { filename: string; timestamp: number }[] = []
  let active = true
  const loop = (async () => {
    while (active) {
      const filename = `frame-${frames.length}.jpg`
      const timestamp = Date.now()
      const current = typeof page === 'function' ? page() : page
      await current.screenshot({
        path: join(frameDir, filename),
        type: 'jpeg',
        quality: 82,
        timeout: 10000,
      })
      frames.push({ filename, timestamp })
      await new Promise((resolve) => setTimeout(resolve, 140))
    }
  })()
  return async () => {
    active = false
    await loop
    const manifest = frames.map((frame, index) => {
      const next = frames[index + 1]
      return `file '${frame.filename}'\nduration ${(next ? next.timestamp - frame.timestamp : 200) / 1000}`
    })
    manifest.push(`file '${frames.at(-1)!.filename}'`)
    await writeFile(join(frameDir, 'frames.txt'), manifest.join('\n'))
    execFileSync(
      'ffmpeg',
      [
        '-hide_banner',
        '-loglevel',
        'error',
        '-y',
        '-f',
        'concat',
        '-safe',
        '0',
        '-i',
        join(frameDir, 'frames.txt'),
        '-vf',
        'fps=15,pad=ceil(iw/2)*2:ceil(ih/2)*2',
        '-c:v',
        'libx264',
        '-crf',
        '19',
        '-pix_fmt',
        'yuv420p',
        '-movflags',
        '+faststart',
        join(dir, filename),
      ],
      { windowsHide: true },
    )
  }
}
