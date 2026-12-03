interface Entry {
  key: string
  send: () => void
  promise: Promise<boolean>
  resolve: (ok: boolean) => void
  timer?: ReturnType<typeof setTimeout>
  expired?: boolean
  finish?: (ok: boolean) => void
}
export class RendererSaveQueue {
  private readonly queues = new Map<number, Entry[]>()
  constructor(private readonly timeout = 120_000) {}
  has(id: number): boolean { return this.queues.has(id) }
  request(id: number, key: string, send: () => void, finish?: (ok: boolean) => void): Promise<boolean> {
    const queue = this.queues.get(id) ?? []
    if (queue[0]?.expired) return Promise.resolve(false)
    const last = queue.at(-1)
    if (last?.key === key) return last.promise
    let resolve!: (ok: boolean) => void
    const promise = new Promise<boolean>(done => { resolve = done })
    queue.push({ key, send, promise, resolve, ...(finish ? { finish } : {}) })
    this.queues.set(id, queue)
    if (queue.length === 1) this.start(id, queue)
    return promise
  }
  private start(id: number, queue: Entry[]): void {
    const entry = queue[0]!
    entry.timer = setTimeout(() => {
      if (this.queues.get(id)?.[0] !== entry) return
      // 旧协议没有回执编号：先隔离超时请求，不能把迟到回执交给下次保存。
      entry.expired = true
      entry.finish?.(false)
      entry.resolve(false)
      for (const next of queue.splice(1)) next.resolve(false)
    }, this.timeout)
    try { entry.send() } catch { this.ack(id, false) }
  }
  ack(id: number, ok: boolean): void {
    const queue = this.queues.get(id)
    const entry = queue?.shift()
    if (!entry || !queue) return
    clearTimeout(entry.timer)
    if (!entry.expired) { entry.finish?.(ok); entry.resolve(ok) }
    if (queue.length) this.start(id, queue)
    else this.queues.delete(id)
  }
  cancel(id: number): void {
    const queue = this.queues.get(id)
    this.queues.delete(id)
    if (!queue) return
    clearTimeout(queue[0]?.timer)
    if (!queue[0]?.expired) queue[0]?.finish?.(false)
    for (const entry of queue) entry.resolve(false)
  }
}
