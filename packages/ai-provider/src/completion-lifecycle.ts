/** 与编辑器无关的补全请求身份、取消和短期缓存。上下文键由宿主负责构造。 */
export interface CompletionTicket { readonly id: string; readonly generation: number }

export class CompletionLifecycle<T> {
  private generation = 0
  private active: CompletionTicket | null = null
  private readonly cache = new Map<string, { value: T; at: number }>()

  constructor(private readonly cancelRequest: (id: string) => void, private readonly limit = 32, private readonly ttlMs = 120_000) {}

  get pending(): boolean { return this.active !== null }

  cancel(): void {
    const old = this.active
    this.active = null
    this.generation++
    if (old) {
      try { this.cancelRequest(old.id) } catch { /* 取消失败也不能使旧结果恢复有效。 */ }
    }
  }

  begin(id: string): CompletionTicket {
    this.cancel()
    return this.active = { id, generation: this.generation }
  }

  matches(ticket: CompletionTicket): boolean {
    return this.active?.id === ticket.id && this.active.generation === ticket.generation
  }

  finish(ticket: CompletionTicket): boolean {
    if (!this.matches(ticket)) return false
    this.active = null
    return true
  }

  get(key: string, now = Date.now()): T | undefined {
    const entry = this.cache.get(key)
    if (!entry) return undefined
    if (now - entry.at >= this.ttlMs || now < entry.at) { this.cache.delete(key); return undefined }
    return entry.value
  }

  remember(key: string, value: T, now = Date.now()): void {
    if (this.limit <= 0 || this.ttlMs <= 0) return
    this.cache.delete(key)
    this.cache.set(key, { value, at: now })
    while (this.cache.size > this.limit) this.cache.delete(this.cache.keys().next().value!)
  }

  clearCache(): void { this.cache.clear() }
}
