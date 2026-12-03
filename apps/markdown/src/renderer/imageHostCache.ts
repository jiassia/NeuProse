import type { ImageHostConfig } from '../shared/ipc'

let cached: { config: ImageHostConfig | null } | null = null

export async function getImageHostConfig(): Promise<ImageHostConfig | null> {
  if (cached) return cached.config
  try {
    const config = await window.markdownApi.getImageHost()
    cached = { config }
    return config
  } catch {
    return null
  }
}

export function setImageHostConfigCache(config: ImageHostConfig | null): void {
  cached = { config }
}
