import { setTimeout as sleep } from 'node:timers/promises'

export interface PageTask<TInput> {
  slideId: string
  input: TInput
  dependencies?: readonly string[]
  expectedPageRevision?: number
  dependencyHash?: string
}

export type PageTaskWorker<TInput, TResult> = (
  task: Readonly<PageTask<TInput>>,
  signal?: AbortSignal,
) => TResult | PromiseLike<TResult>

export interface PageTaskQueueOptions {
  maxConcurrency: number
  maxRetries?: number
  retryDelayMs?: number | ((attempt: number, error: unknown) => number)
  isRetryable?: (error: unknown) => boolean
  signal?: AbortSignal
}

export class PageRevisionConflictError extends Error {
  readonly code = 'PAGE_REVISION_CONFLICT'

  constructor(
    readonly slideId: string,
    readonly expectedPageRevision: number,
    readonly actualPageRevision: number,
    readonly userEdited: boolean,
  ) {
    super(
      `页面 ${slideId} 存在版本冲突：期望 ${expectedPageRevision}，当前 ${actualPageRevision}${userEdited ? '，且已手工编辑' : ''}`,
    )
    this.name = 'PageRevisionConflictError'
  }
}

export type PageTaskStatus =
  'pending' | 'running' | 'completed' | 'failed' | 'blocked' | 'cancelled' | 'conflict'
type TerminalStatus = Exclude<PageTaskStatus, 'pending' | 'running'>

export interface PageTaskTimeline<TResult> {
  slideId: string
  status: PageTaskStatus
  attempts: number
  reused: boolean
  startedAtMs?: number
  finishedAtMs?: number
  durationMs?: number
  result?: TResult
  error?: string
  errorCode?: string
}

export interface CompletedPageSnapshot<TResult> {
  slideId: string
  revision: number
  dependencyHash: string
  result: TResult
}

export interface PageTaskQueueSnapshot<TInput, TResult> {
  version: 1
  tasks: PageTask<TInput>[]
  timeline: PageTaskTimeline<TResult>[]
  pageVersions: [string, number][]
  userEditedPages: string[]
  completedPages: CompletedPageSnapshot<TResult>[]
}

interface ErrorDetails {
  name?: unknown
  message?: unknown
  code?: unknown
  status?: unknown
  statusCode?: unknown
  response?: { status?: unknown }
  retryable?: unknown
}

function errorFields(error: unknown): {
  name?: unknown
  code?: string
  message: string
  statuses?: unknown[]
  retryable?: unknown
} {
  try {
    const value = typeof error === 'object' && error !== null ? (error as ErrorDetails) : undefined
    const rawCode = value?.code
    const code =
      typeof rawCode === 'string' || typeof rawCode === 'number' ? String(rawCode) : undefined
    const rawMessage = value?.message
    return {
      name: value?.name,
      code,
      message: typeof rawMessage === 'string' ? rawMessage : String(error),
      statuses: [value?.status, value?.statusCode, value?.response?.status],
      retryable: value?.retryable,
    }
  } catch {
    return { message: '无法读取页面任务错误详情' }
  }
}

function defaultIsRetryable(error: unknown): boolean {
  const { statuses, retryable, code, message } = errorFields(error)
  return (
    retryable === true ||
    statuses?.some(
      (status) =>
        (typeof status === 'number' || typeof status === 'string') &&
        /^(429|502|503|504)$/.test(String(status)),
    ) === true ||
    /\b(?:429|502|503|504|too many requests|rate[\s_-]*limit\w*|time[\s_-]*out|timed out|ETIMEDOUT|ECONNRESET|transient)\b|限流|超时|连接重置/i.test(
      `${code ?? ''} ${message}`,
    )
  )
}

function requireInteger(value: number, min: number, label: string): void {
  if (!Number.isSafeInteger(value) || value < min)
    throw new RangeError(`${label} 必须是大于等于 ${min} 的安全整数`)
}

function requireDelay(value: number): void {
  if (!Number.isFinite(value) || value < 0 || value > 2_147_483_647) {
    throw new RangeError('重试延迟必须是可由计时器表示的非负毫秒数')
  }
}

interface TaskNode<TInput, TResult> {
  task: PageTask<TInput> & { expectedPageRevision: number }
  entry: PageTaskTimeline<TResult>
  dependents: TaskNode<TInput, TResult>[]
  remaining: number
  blockedBy?: string
}

function buildGraph<TInput, TResult>(
  tasks: readonly (PageTask<TInput> & { expectedPageRevision: number })[],
) {
  const nodes = new Map<string, TaskNode<TInput, TResult>>()
  for (const task of tasks) {
    if (!task.slideId.trim() || nodes.has(task.slideId))
      throw new Error(`页面任务 ID 为空或重复：${task.slideId}`)
    nodes.set(task.slideId, {
      task,
      dependents: [],
      remaining: task.dependencies?.length ?? 0,
      entry: { slideId: task.slideId, status: 'pending', attempts: 0, reused: false },
    })
  }
  for (const node of nodes.values()) {
    for (const id of node.task.dependencies ?? []) {
      const parent = nodes.get(id)
      if (!parent) throw new Error(`页面 ${node.task.slideId} 缺失依赖：${id}`)
      parent.dependents.push(node)
    }
  }

  const roots = [...nodes.values()].filter((node) => node.remaining === 0)
  const sorted = [...roots]
  const degrees = new Map([...nodes.values()].map((node) => [node, node.remaining]))
  for (let cursor = 0; cursor < sorted.length; cursor++) {
    for (const child of sorted[cursor].dependents) {
      const remaining = degrees.get(child)! - 1
      degrees.set(child, remaining)
      if (remaining === 0) sorted.push(child)
    }
  }
  if (sorted.length !== nodes.size) throw new Error('页面任务存在循环依赖')
  return { nodes, ready: roots }
}

function finish<TResult>(
  entry: PageTaskTimeline<TResult>,
  status: TerminalStatus,
  error?: string,
  errorCode?: string,
): void {
  const now = Date.now()
  entry.status = status
  entry.finishedAtMs = now
  entry.durationMs = entry.startedAtMs === undefined ? 0 : now - entry.startedAtMs
  if (error !== undefined) entry.error = error
  if (errorCode !== undefined) entry.errorCode = errorCode
}

export class PageTaskQueue<TInput, TResult> {
  private readonly maxConcurrency: number
  private readonly maxRetries: number
  private readonly retryDelayMs: NonNullable<PageTaskQueueOptions['retryDelayMs']>
  private readonly isRetryable: NonNullable<PageTaskQueueOptions['isRetryable']>
  private readonly signal?: AbortSignal
  private readonly pageVersions = new Map<string, number>()
  private readonly userEditedPages = new Set<string>()
  private readonly completedPages = new Map<string, CompletedPageSnapshot<TResult>>()
  private readonly activeWrites = new Map<string, symbol>()
  private tasks: PageTask<TInput>[] = []
  private timeline: PageTaskTimeline<TResult>[] = []
  private running = false

  constructor(options: PageTaskQueueOptions) {
    this.maxConcurrency = options.maxConcurrency
    this.maxRetries = options.maxRetries ?? 2
    this.retryDelayMs = options.retryDelayMs ?? 0
    this.isRetryable = options.isRetryable ?? defaultIsRetryable
    this.signal = options.signal
    requireInteger(this.maxConcurrency, 1, 'maxConcurrency')
    requireInteger(this.maxRetries, 0, 'maxRetries')
    if (typeof this.retryDelayMs === 'number') requireDelay(this.retryDelayMs)
  }

  getPageRevision(slideId: string): number {
    return this.pageVersions.get(slideId) ?? 0
  }

  setPageRevision(slideId: string, revision: number): void {
    requireInteger(revision, 0, 'pageRevision')
    if (this.getPageRevision(slideId) !== revision) this.invalidatePage(slideId)
    this.pageVersions.set(slideId, revision)
  }

  bumpPageRevision(slideId: string): number {
    const revision = this.getPageRevision(slideId) + 1
    this.setPageRevision(slideId, revision)
    return revision
  }

  markUserEdited(slideId: string): void {
    this.userEditedPages.add(slideId)
    this.invalidatePage(slideId)
  }

  clearUserEdited(slideId: string): void {
    this.userEditedPages.delete(slideId)
  }

  isUserEdited(slideId: string): boolean {
    return this.userEditedPages.has(slideId)
  }

  private invalidatePage(slideId: string): void {
    this.completedPages.delete(slideId)
    this.activeWrites.delete(slideId)
  }

  exportSnapshot(): PageTaskQueueSnapshot<TInput, TResult> {
    const snapshot: PageTaskQueueSnapshot<TInput, TResult> = {
      version: 1,
      tasks: this.tasks,
      timeline: this.timeline,
      pageVersions: [...this.pageVersions],
      userEditedPages: [...this.userEditedPages],
      completedPages: [...this.completedPages.values()],
    }
    return JSON.parse(JSON.stringify(snapshot)) as PageTaskQueueSnapshot<TInput, TResult>
  }

  restoreSnapshot(snapshot: PageTaskQueueSnapshot<TInput, TResult>): void {
    if (this.running) throw new Error('调度期间不能恢复快照')
    if (snapshot.version !== 1) throw new Error('不支持的页面任务快照版本')
    const restored = JSON.parse(JSON.stringify(snapshot)) as PageTaskQueueSnapshot<TInput, TResult>
    this.tasks = restored.tasks
    this.timeline = restored.timeline.map((entry) =>
      entry.status === 'running'
        ? { slideId: entry.slideId, status: 'pending', attempts: 0, reused: false }
        : entry,
    )
    this.pageVersions.clear()
    for (const [id, revision] of restored.pageVersions) this.pageVersions.set(id, revision)
    this.userEditedPages.clear()
    for (const id of restored.userEditedPages) this.userEditedPages.add(id)
    this.completedPages.clear()
    for (const page of restored.completedPages) this.completedPages.set(page.slideId, page)
  }

  static fromSnapshot<TInput, TResult>(
    snapshot: PageTaskQueueSnapshot<TInput, TResult>,
    options: PageTaskQueueOptions,
  ): PageTaskQueue<TInput, TResult> {
    const queue = new PageTaskQueue<TInput, TResult>(options)
    queue.restoreSnapshot(snapshot)
    return queue
  }

  resume(worker: PageTaskWorker<TInput, TResult>): Promise<PageTaskTimeline<TResult>[]> {
    return this.run(this.tasks, worker)
  }

  async run(
    tasks: readonly PageTask<TInput>[],
    worker: PageTaskWorker<TInput, TResult>,
  ): Promise<PageTaskTimeline<TResult>[]> {
    if (this.running) throw new Error('同一页面任务队列不能同时执行多个任务图')
    const prepared = tasks.map((task) => {
      const expectedPageRevision = task.expectedPageRevision ?? this.getPageRevision(task.slideId)
      requireInteger(expectedPageRevision, 0, 'expectedPageRevision')
      return { ...task, dependencies: [...new Set(task.dependencies)], expectedPageRevision }
    })
    const { nodes, ready } = buildGraph<TInput, TResult>(prepared)
    this.tasks = prepared
    this.timeline = [...nodes.values()].map((node) => node.entry)
    this.running = true
    const signal = this.signal
    let removeAbortListener: (() => void) | undefined
    try {
      await new Promise<void>((resolve) => {
        let cursor = 0
        let active = 0
        const cancelPending = () => {
          for (const { entry } of nodes.values()) {
            if (entry.status === 'pending') finish(entry, 'cancelled')
          }
          if (active === 0) resolve()
        }
        const pump = () => {
          while (!signal?.aborted && active < this.maxConcurrency && cursor < ready.length) {
            const node = ready[cursor++]
            if (node.blockedBy !== undefined) {
              finish(node.entry, 'blocked', `上游页面未完成：${node.blockedBy}`)
              release(node)
            } else {
              active++
              void this.execute(node, worker).then(() => {
                active--
                if (!signal?.aborted) release(node)
                pump()
              })
            }
          }
          if (active === 0) resolve()
        }
        const release = (node: TaskNode<TInput, TResult>) => {
          for (const child of node.dependents) {
            if (node.entry.status !== 'completed') child.blockedBy ??= node.task.slideId
            if (--child.remaining === 0) ready.push(child)
          }
        }
        signal?.addEventListener('abort', cancelPending, { once: true })

        removeAbortListener = () => signal?.removeEventListener('abort', cancelPending)
        if (signal?.aborted) cancelPending()
        else pump()
      })
      return this.timeline.map((entry) => ({ ...entry }))
    } finally {
      removeAbortListener?.()
      this.running = false
    }
  }

  private async execute(
    node: TaskNode<TInput, TResult>,
    worker: PageTaskWorker<TInput, TResult>,
  ): Promise<void> {
    const { task, entry } = node
    const { slideId, expectedPageRevision, dependencyHash } = task
    const signal = this.signal
    const writeToken = Symbol(slideId)
    this.activeWrites.set(slideId, writeToken)
    const assertWritable = () => {
      const revision = this.getPageRevision(slideId)
      const edited = this.isUserEdited(slideId)
      if (
        edited ||
        revision !== expectedPageRevision ||
        this.activeWrites.get(slideId) !== writeToken
      ) {
        throw new PageRevisionConflictError(slideId, expectedPageRevision, revision, edited)
      }
    }
    try {
      assertWritable()
      const cached = this.completedPages.get(slideId)
      if (
        cached &&
        cached.revision === expectedPageRevision &&
        cached.dependencyHash === dependencyHash
      ) {
        entry.result = cached.result
        entry.reused = true
        finish(entry, 'completed')
        return
      }

      this.completedPages.delete(slideId)
      const workerTask = Object.freeze({
        ...task,
        dependencies: Object.freeze([...(task.dependencies ?? [])]),
      })
      entry.status = 'running'
      for (;;) {
        signal?.throwIfAborted()
        assertWritable()
        entry.startedAtMs ??= Date.now()
        entry.attempts++
        let result: TResult
        try {
          result = await worker(workerTask, signal)
        } catch (error) {
          signal?.throwIfAborted()
          assertWritable()
          const { name, code } = errorFields(error)
          if (
            name === 'AbortError' ||
            code === 'PAGE_REVISION_CONFLICT' ||
            entry.attempts > this.maxRetries ||
            !this.isRetryable(error)
          )
            throw error
          const delay =
            typeof this.retryDelayMs === 'function'
              ? this.retryDelayMs(entry.attempts, error)
              : this.retryDelayMs
          requireDelay(delay)
          if (delay > 0) await sleep(delay, undefined, { signal })
          continue
        }
        signal?.throwIfAborted()
        assertWritable()
        if (dependencyHash !== undefined) {
          this.completedPages.set(slideId, {
            slideId,
            revision: expectedPageRevision,
            dependencyHash,
            result,
          })
        }
        entry.result = result
        finish(entry, 'completed')
        return
      }
    } catch (error) {
      const { name, code, message } = errorFields(error)
      if (signal?.aborted || name === 'AbortError') finish(entry, 'cancelled', message, code)
      else if (code === 'PAGE_REVISION_CONFLICT') finish(entry, 'conflict', message, code)
      else finish(entry, 'failed', message, code)
    } finally {
      this.activeWrites.delete(slideId)
    }
  }
}
