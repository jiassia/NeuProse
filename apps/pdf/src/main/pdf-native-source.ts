import { createHash } from 'node:crypto'

export const pdfSourceSha256 = (bytes: Uint8Array) =>
  createHash('sha256').update(bytes).digest('hex')

export class PdfNativeSourceVersions {
  private path?: string
  private versions = new Map<string, Uint8Array>()
  private activeSourceSha256?: string
  private stagedSha256?: string
  private disk?: { path: string; sha256: string }

  baseline() {
    return this.disk ? { ...this.disk } : undefined
  }

  rememberOpened(path: string, bytes: Uint8Array): void {
    if (this.path !== path) {
      this.versions.clear()
      this.activeSourceSha256 = undefined
      this.stagedSha256 = undefined
    }
    this.path = path
    const sha256 = pdfSourceSha256(bytes)
    this.versions.set(sha256, new Uint8Array(bytes))
    this.disk = { path, sha256 }

    this.activeSourceSha256 ??= sha256
    this.trim()
  }

  rememberSerialized(path: string, bytes: Uint8Array): void {
    if (path !== this.path)
      throw new Error('HANDLE_STALE: PDF serialization belongs to another path')
    const sha256 = pdfSourceSha256(bytes)
    this.versions.set(sha256, new Uint8Array(bytes))
    this.stagedSha256 = sha256
    this.trim()
  }

  source(path: string, sha256?: string): Uint8Array {
    if (path !== this.path)
      throw new Error('HANDLE_STALE: PDF source belongs to another opened path')
    const selected = sha256 ?? this.disk?.sha256
    if (!selected || !/^[a-f0-9]{64}$/i.test(selected) || !this.versions.has(selected))
      throw new Error('SOURCE_VERSION_UNAVAILABLE: The PDF source was not opened by this view')
    this.activeSourceSha256 = selected
    const bytes = new Uint8Array(this.versions.get(selected)!)
    this.trim()
    return bytes
  }

  commit(path: string, sha256: string): void {
    if (path !== this.path || !this.versions.has(sha256))
      throw new Error('INVALID_SAVE_RECEIPT: PDF commit has no verified native source bytes')
    this.disk = { path, sha256 }
    this.trim()
  }

  rename(oldPath: string, path: string): void {
    if (this.path !== oldPath) return
    this.path = path
    if (this.disk) this.disk = { path, sha256: this.disk.sha256 }
  }

  private trim(): void {
    for (const sha256 of this.versions.keys())
      if (
        sha256 !== this.activeSourceSha256 &&
        sha256 !== this.disk?.sha256 &&
        sha256 !== this.stagedSha256
      )
        this.versions.delete(sha256)
  }
}
