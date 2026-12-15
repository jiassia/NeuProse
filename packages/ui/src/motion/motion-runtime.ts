export type MotionMode = 'standard' | 'quiet' | 'reduced'

export interface ScopeIdentity {
  documentId?: string
  conversationId?: string
  runId?: string
  rendererEpoch?: number | string
  sessionId?: string
  revision?: number | string
  toolCallId?: string
  operationId?: string
  childSessionId?: string
}

const MODES = new Set<MotionMode>(['standard', 'quiet', 'reduced'])

function finite(value: unknown, fallback: number): number {
  return typeof value === 'number' && Number.isFinite(value) ? value : fallback
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value))
}

function sameScope(a: ScopeIdentity, b: ScopeIdentity): boolean {
  const keys = ['documentId', 'conversationId', 'runId', 'rendererEpoch', 'sessionId'] as const
  return keys.every((key) => (a[key] === undefined ? b[key] === undefined : a[key] === b[key]))
}

export interface SpringOptions {
  min?: number
  max?: number
  stiffness?: number
  damping?: number
  mass?: number
  positionEpsilon?: number
  velocityEpsilon?: number
  maxElapsedMs?: number
}

export class SpringValue {
  min: number
  max: number
  stiffness: number
  damping: number
  mass: number
  positionEpsilon: number
  velocityEpsilon: number
  maxElapsedMs: number
  value: number
  target: number
  velocity: number

  constructor(initial = 0, options: SpringOptions = {}) {
    this.min = options.min ?? -Infinity
    this.max = options.max ?? Infinity
    if (!(this.min <= this.max)) throw new RangeError('min 不能大于 max')
    this.stiffness = clamp(finite(options.stiffness, 280), 1, 2000)
    this.damping = clamp(finite(options.damping, 26), 1, 200)
    this.mass = clamp(finite(options.mass, 1), 0.1, 20)
    this.positionEpsilon = Math.max(0.00001, finite(options.positionEpsilon, 0.01))
    this.velocityEpsilon = Math.max(0.00001, finite(options.velocityEpsilon, 0.01))
    this.maxElapsedMs = clamp(finite(options.maxElapsedMs, 64), 1, 100)
    this.value = clamp(finite(initial, 0), this.min, this.max)
    this.target = this.value
    this.velocity = 0
  }

  setTarget(next: number): this {
    if (!Number.isFinite(next)) throw new TypeError('弹簧目标值必须为有限数字')
    this.target = clamp(next, this.min, this.max)
    return this
  }

  snap(next = this.target): number {
    if (!Number.isFinite(next)) throw new TypeError('弹簧数值必须为有限数字')
    this.value = this.target = clamp(next, this.min, this.max)
    this.velocity = 0
    return this.value
  }

  get settled(): boolean {
    return (
      Math.abs(this.value - this.target) <= this.positionEpsilon &&
      Math.abs(this.velocity) <= this.velocityEpsilon
    )
  }

  tick(elapsedMs: number): number {
    const elapsed = clamp(finite(elapsedMs, 0), 0, this.maxElapsedMs)
    if (!elapsed) return this.value

    const stabilityMs = Math.min(
      4,
      (200 * this.mass) / this.damping,
      200 * Math.sqrt(this.mass / this.stiffness),
    )
    const steps = Math.max(1, Math.ceil(elapsed / stabilityMs))
    const dt = elapsed / steps / 1000
    for (let index = 0; index < steps; index++) {
      const acceleration =
        (-this.stiffness * (this.value - this.target) - this.damping * this.velocity) / this.mass
      this.velocity += acceleration * dt
      this.value += this.velocity * dt
      if (this.value < this.min) {
        this.value = this.min
        if (this.velocity < 0) this.velocity = 0
      } else if (this.value > this.max) {
        this.value = this.max
        if (this.velocity > 0) this.velocity = 0
      }
    }
    if (this.settled) {
      this.value = this.target
      this.velocity = 0
    }
    return this.value
  }
}

export interface TokenPacemakerOptions {
  intervalMs?: number
  targetLagMs?: number
  maxLagMs?: number
  maxBacklog?: number
  locale?: string
  reducedMotion?: boolean
  onDisplay?: (text: string) => void
}

export interface TokenPacemakerSnapshot {
  readonly receivedText: string
  readonly displayText: string
  readonly pendingGraphemes: number
  readonly complete: boolean
  readonly displayOnly: true
}

export class TokenPacemaker {
  intervalMs: number
  targetLagMs: number
  maxLagMs: number
  maxBacklog: number
  private segmenter: Intl.Segmenter | null
  reducedMotion: boolean
  private onDisplay: ((text: string) => void) | null
  private now = 0
  private lastTick = 0
  receivedText = ''
  displayText = ''
  private clusters: string[] = []
  private arrivals: number[] = []
  private visibleCount = 0
  completed = false
  lastFlushReason = ''

  private _lastSegmentedLen = 0

  constructor(options: TokenPacemakerOptions = {}) {

    this.intervalMs = clamp(finite(options.intervalMs, 16), 16, 50)
    this.targetLagMs = clamp(finite(options.targetLagMs, 84), 30, 180)
    this.maxLagMs = Math.max(this.targetLagMs, clamp(finite(options.maxLagMs, 260), 50, 500))
    this.maxBacklog = Math.max(1, Math.floor(finite(options.maxBacklog, 160)))
    this.segmenter =
      typeof Intl?.Segmenter === 'function'
        ? new Intl.Segmenter(options.locale, { granularity: 'grapheme' })
        : null
    this.reducedMotion = Boolean(options.reducedMotion)
    this.onDisplay = typeof options.onDisplay === 'function' ? options.onDisplay : null
    this.reset('', 0)
  }

  private _clock(now: number): number {
    if (!Number.isFinite(now)) throw new TypeError('时间戳必须为有限数字')
    this.now = Math.max(this.now ?? now, now)
    return this.now
  }

  private _emit(text: string): void {
    if (text === this.displayText) return
    this.displayText = text
    this.onDisplay?.(text)
  }

  // Only the pending suffix is bounded. Avoid rebuilding the visible prefix on every frame.
  private emitVisible(): void {
    let end = this._lastSegmentedLen
    for (let i = this.clusters.length - 1; i >= this.visibleCount; i--) {
      end -= this.clusters[i]!.length
    }
    if (end > this.displayText.length) this._emit(this.receivedText.slice(0, end))
  }

  private _resegment(now: number): void {

    const ready = this.receivedText.replace(/[\uD800-\uDBFF]$/, '')
    if (!this.segmenter) {
      this.clusters = ready ? [ready] : []
      this.arrivals = this.clusters.map(() => now)
      this._lastSegmentedLen = ready.length
      this.visibleCount = Math.min(this.visibleCount, this.clusters.length)
      return
    }

    if (this.clusters.length > 0 && ready.length >= this._lastSegmentedLen) {
      const lastCluster = this.clusters[this.clusters.length - 1]!
      const tailStart = this._lastSegmentedLen - lastCluster.length
      if (tailStart >= 0 && ready.startsWith(lastCluster, tailStart)) {
        const tailSlice = ready.slice(tailStart)
        const tailSegs = [...this.segmenter.segment(tailSlice)].map((item) => item.segment)
        if (ready.endsWith('\u200d') && tailSegs.length) tailSegs.pop()
        const lastArrival = this.arrivals[this.arrivals.length - 1] ?? now
        this.clusters.pop()
        this.arrivals.pop()
        for (let i = 0; i < tailSegs.length; i += 1) {
          this.clusters.push(tailSegs[i]!)
          this.arrivals.push(i === 0 ? lastArrival : now)
        }
        this._lastSegmentedLen = tailStart + tailSegs.reduce((acc, s) => acc + s.length, 0)
        this.visibleCount = Math.min(this.visibleCount, this.clusters.length)
        return
      }
    }

    const segments = [...this.segmenter.segment(ready)].map((item) => item.segment)
    if (ready.endsWith('\u200d') && segments.length) segments.pop()
    let common = 0
    while (
      common < segments.length &&
      common < this.clusters.length &&
      segments[common] === this.clusters[common]
    ) {
      common++
    }
    const arrivals: number[] = segments.map((_, index) =>
      index < common
        ? (this.arrivals[index] ?? now)
        : index === common
          ? (this.arrivals[index] ?? now)
          : now,
    )
    this.clusters = segments
    this.arrivals = arrivals
    this._lastSegmentedLen = segments.reduce((acc, s) => acc + s.length, 0)
    this.visibleCount = Math.min(this.visibleCount, segments.length)
    const visible = segments.slice(0, this.visibleCount).join('')
    if (visible.length >= this.displayText.length || !this.receivedText.startsWith(this.displayText)) {
      this._emit(visible)
    }
  }

  reset(authoritativeText = '', now = 0): TokenPacemakerSnapshot {
    if (typeof authoritativeText !== 'string') throw new TypeError('文本必须为字符串')
    const previousDisplay = this.displayText
    this.now = finite(now, 0)
    this.lastTick = this.now
    this.receivedText = authoritativeText
    this.clusters = this.segmenter
      ? [...this.segmenter.segment(authoritativeText)].map((item) => item.segment)
      : [authoritativeText]
    this._lastSegmentedLen = authoritativeText.length
    this.arrivals = this.clusters.map(() => this.now)
    this.visibleCount = this.clusters.length
    this.displayText = authoritativeText
    this.completed = false
    if (previousDisplay !== authoritativeText) this.onDisplay?.(authoritativeText)
    return this.snapshot()
  }

  append(text: string, now: number): TokenPacemakerSnapshot {
    if (this.completed) throw new Error('流已结束：开始新消息前请先 reset')
    if (typeof text !== 'string') throw new TypeError('增量文本必须为字符串')
    const at = this._clock(now)
    this.receivedText += text
    if (this.reducedMotion || !this.segmenter) return this.flush('unanimated')
    this._resegment(at)
    // A combining mark can extend the last visible cluster without adding a pending one.
    if (this.visibleCount === this.clusters.length) this.emitVisible()
    const minimumVisible = Math.max(0, this.clusters.length - this.maxBacklog)
    if (minimumVisible > this.visibleCount) {
      this.visibleCount = minimumVisible
      this.emitVisible()
    }
    return this.snapshot()
  }

  tick(now: number): TokenPacemakerSnapshot {
    const at = this._clock(now)
    if (this.completed || this.reducedMotion || !this.segmenter) return this.flush('unanimated')
    const pending = this.clusters.length - this.visibleCount
    if (!pending) return this.snapshot()
    const oldest = this.arrivals[this.visibleCount] ?? at
    const lag = at - oldest
    if (lag >= this.maxLagMs) return this.flush('lag-budget')
    const elapsed = at - this.lastTick
    if (elapsed < this.intervalMs) return this.snapshot()
    this.lastTick = at

    const lagPressure = clamp(lag / Math.max(1, this.maxLagMs), 0, 1)
    const effectiveTarget = Math.max(24, this.targetLagMs * (1 - 0.55 * lagPressure))
    const amount = Math.max(
      1,
      Math.ceil((pending * Math.min(elapsed, effectiveTarget)) / effectiveTarget),
    )
    this.visibleCount = Math.min(this.clusters.length, this.visibleCount + amount)
    this.emitVisible()
    return this.snapshot()
  }

  flush(reason = 'explicit'): TokenPacemakerSnapshot {
    this.visibleCount = this.clusters.length
    const ready = this.completed
      ? this.receivedText
      : this.receivedText.replace(/[\uD800-\uDBFF]$/, '')
    this._emit(ready)
    this.lastFlushReason = reason
    return this.snapshot()
  }

  finish(finalAuthoritativeText?: string, now = this.now): TokenPacemakerSnapshot {
    this._clock(now)
    if (finalAuthoritativeText !== undefined) {
      if (typeof finalAuthoritativeText !== 'string') throw new TypeError('终态文本必须为字符串')
      this.receivedText = finalAuthoritativeText
      this.clusters = this.segmenter
        ? [...this.segmenter.segment(finalAuthoritativeText)].map((item) => item.segment)
        : [finalAuthoritativeText]
      this.arrivals = this.clusters.map(() => this.now)
    }
    this.completed = true
    return this.flush('authoritative-settlement')
  }

  setReducedMotion(enabled: boolean): TokenPacemakerSnapshot {
    if (this.reducedMotion && !enabled && !this.completed) this.reset(this.receivedText, this.now)
    this.reducedMotion = Boolean(enabled)
    return this.reducedMotion ? this.flush('reduced-motion') : this.snapshot()
  }

  snapshot(): TokenPacemakerSnapshot {
    return Object.freeze({
      receivedText: this.receivedText,
      displayText: this.displayText,
      pendingGraphemes: Math.max(0, this.clusters.length - this.visibleCount),
      complete: this.completed,
      displayOnly: true,
    })
  }
}

export interface MotionPolicyOptions {
  mode?: MotionMode
  prefersReducedMotion?: boolean
  highContrast?: boolean
}

export class MotionPolicy {
  mode: MotionMode
  prefersReducedMotion: boolean
  highContrast: boolean

  constructor({
    mode = 'standard',
    prefersReducedMotion = false,
    highContrast = false,
  }: MotionPolicyOptions = {}) {
    if (!MODES.has(mode)) throw new TypeError('未知动效档位')
    this.mode = mode
    this.prefersReducedMotion = Boolean(prefersReducedMotion)
    this.highContrast = Boolean(highContrast)
  }

  resolve() {
    const reduced = this.prefersReducedMotion || this.mode === 'reduced'
    const quiet = this.mode === 'quiet'
    return Object.freeze({
      mode: reduced ? ('reduced' as const) : this.mode,
      spatialSpring: !reduced,
      crossPanelTravel: !reduced && !quiet,
      blur: !reduced && !quiet && !this.highContrast,
      continuousPulse: !reduced && !quiet,
      maxDecorativeEffects: reduced ? 0 : quiet ? 1 : 4,
      textPacing: !reduced,
      fadeMs: reduced ? 80 : quiet ? 100 : 140,
      material: this.highContrast ? ('solid' as const) : ('translucent-controls-only' as const),
      automaticallyEnableFollow: false as const,
    })
  }

  shouldExpandTasks({
    activeMs,
    userRequested = false,
    terminal = false,
  }: {
    activeMs: number
    userRequested?: boolean
    terminal?: boolean
  }): boolean {
    return Boolean(userRequested || (!terminal && activeMs >= 2000))
  }
}

export interface TargetCandidate extends ScopeIdentity {
  targetKey: string
  valid?: boolean
}

export class FocusArbiter {
  idleMs: number
  scope: Readonly<ScopeIdentity> | null = null
  private targets = new Map<string, Readonly<TargetCandidate>>()
  private pointers = new Set<string>()
  private composing = false
  private modal = false
  private lastUserActivity = -Infinity
  followEnabled = false

  constructor({ idleMs = 1200 }: { idleMs?: number } = {}) {
    this.idleMs = Math.max(0, finite(idleMs, 1200))
  }

  setScope(scope: ScopeIdentity): boolean {
    for (const key of ['documentId', 'runId', 'rendererEpoch', 'revision'] as const) {
      if (scope?.[key] === undefined || scope[key] === '') throw new TypeError(`缺少 ${key}`)
    }
    if (!scope.conversationId && !scope.sessionId) {
      throw new TypeError('缺少 conversationId 或 sessionId')
    }
    if (this.scope && sameScope(this.scope, scope) && this.scope.revision === scope.revision) {
      return false
    }
    this.scope = Object.freeze({ ...scope })
    this.targets.clear()
    this.followEnabled = false
    return true
  }

  registerTarget(target: TargetCandidate): boolean {
    if (!this.scope || !target?.targetKey || target.revision !== this.scope.revision) return false
    this.targets.set(target.targetKey, Object.freeze({ ...target }))
    return true
  }

  invalidateTarget(targetKey: string): void {
    this.targets.delete(targetKey)
  }

  clear(): void {
    this.targets.clear()
    this.followEnabled = false
  }

  setFollowEnabled(enabled: boolean): void {
    this.followEnabled = Boolean(enabled)
  }

  setModal(active: boolean): void {
    this.modal = Boolean(active)
  }

  userActivity(
    kind: 'pointer-down' | 'pointer-up' | 'pointer-cancel' | 'composition-start' | 'composition-end' | 'scroll' | 'key',
    now: number,
    pointerId = 'primary',
  ): void {
    if (!Number.isFinite(now)) throw new TypeError('时间戳必须为有限数字')
    this.lastUserActivity = Math.max(this.lastUserActivity, now)
    if (kind === 'pointer-down') this.pointers.add(pointerId)
    if (kind === 'pointer-up' || kind === 'pointer-cancel') this.pointers.delete(pointerId)
    if (kind === 'composition-start') this.composing = true
    if (kind === 'composition-end') this.composing = false

    this.followEnabled = false
  }

  request(
    candidate: TargetCandidate,
    { reason = 'hover', now = 0 }: { reason?: 'user' | 'hover' | 'follow'; now?: number } = {},
  ) {
    const deny = (why: string) =>
      Object.freeze({ allowed: false, highlight: false, reveal: false, reason: why })
    if (!Number.isFinite(now)) return deny('invalid-clock')
    if (!this.scope || !candidate || !sameScope(this.scope, candidate)) {
      return deny('scope-mismatch')
    }
    const target = this.targets.get(candidate.targetKey)
    if (!target || candidate.revision !== this.scope.revision || target.revision !== candidate.revision) {
      return deny('stale-target')
    }
    if (target.valid === false) return deny('invalid-target')
    if (this.modal || this.composing || this.pointers.size) return deny('user-owns-focus')
    const explicit = reason === 'user'
    if (!explicit && now - this.lastUserActivity < this.idleMs) return deny('user-active')
    if (!['user', 'hover', 'follow'].includes(reason)) return deny('unknown-reason')
    const reveal = explicit || (reason === 'follow' && this.followEnabled)
    return Object.freeze({
      allowed: true,
      highlight: true,
      reveal,
      reason: reveal ? 'reveal-authorized' : 'highlight-only',
    })
  }
}

export type PillPhase =
  | 'preparing'
  | 'waiting'
  | 'executing'
  | 'stopping'
  | 'stopped'
  | 'committed'
  | 'completed'
  | 'saved'
  | 'partial'
  | 'failed'
  | 'unknown'

export interface PillState {
  readonly identity: Readonly<ScopeIdentity>
  readonly summary: string
  readonly phase: PillPhase
  readonly executionObserved: boolean
  readonly stopRequested: boolean
  readonly artifactState: 'none' | 'committed' | 'saved'
  readonly stillDirty: boolean | undefined
  readonly receiptId: string | undefined
  readonly error: string | undefined
}

const terminalPhases = new Set<PillPhase>([
  'completed',
  'saved',
  'partial',
  'failed',
  'stopped',
  'unknown',
])

const validPillPhases = new Set([
  'queued',
  'running',
  'waiting',
  'fencing',
  'stopped',
  'completed',
  'partial',
  'failed',
  'interrupted',
  'unknown',
])

export function createPillState(identity: ScopeIdentity, summary = '准备操作'): PillState {
  if (!identity?.documentId || !identity?.runId) {
    throw new TypeError('工具胶囊需要 documentId 与 runId 身份')
  }
  return Object.freeze({
    identity: Object.freeze({ ...identity }),
    summary,
    phase: 'preparing',
    executionObserved: false,
    stopRequested: false,
    artifactState: 'none',
    stillDirty: undefined,
    receiptId: undefined,
    error: undefined,
  })
}

export interface PillEvent {
  type:
    | 'parameters.delta'
    | 'parameters.complete'
    | 'native.started'
    | 'stop.requested'
    | 'stop.confirmed'
    | 'native.result'
    | 'runtime.task'
    | 'animation.finished'
  identity: ScopeIdentity
  confirmed?: boolean
  status?: string
  result?: {
    status?: string
    sideEffect?: string
    message?: string
    confirmed?: boolean
    receiptId?: string
    stillDirty?: boolean
    reopenedSuccessfully?: boolean
  }
}

export function reducePill(state: PillState, event: PillEvent): PillState {
  if (!event || !event.identity || !sameScope(state.identity, event.identity)) return state
  for (const key of ['toolCallId', 'operationId', 'childSessionId'] as const) {
    if (state.identity[key] !== undefined && state.identity[key] !== event.identity[key]) {
      return state
    }
  }
  const next = (changes: Partial<PillState>): PillState => Object.freeze({ ...state, ...changes })
  switch (event.type) {
    case 'parameters.delta':
    case 'parameters.complete':
      return state.executionObserved || terminalPhases.has(state.phase) || state.stopRequested
        ? state
        : next({ phase: event.type === 'parameters.complete' ? 'waiting' : 'preparing' })
    case 'native.started':
      return terminalPhases.has(state.phase)
        ? state
        : next({
            phase: state.stopRequested ? 'stopping' : 'executing',
            executionObserved: true,
          })
    case 'stop.requested':
      return terminalPhases.has(state.phase)
        ? state
        : next({ phase: 'stopping', stopRequested: true })
    case 'stop.confirmed':
      return event.confirmed === true
        ? next({ phase: 'stopped', stopRequested: false })
        : state
    case 'native.result': {
      const result = event.result ?? {}
      if (result.status === 'unknown' || result.sideEffect === 'may-have-occurred') {
        return next({ phase: 'unknown', error: result.message ?? '操作结果待核对' })
      }
      if (result.status === 'failed') {
        return next({ phase: 'failed', error: result.message ?? '操作失败' })
      }
      if (result.status === 'partial') {
        return next({ phase: 'partial', error: result.message })
      }
      if (result.status !== 'committed' && result.status !== 'saved') return state
      if (result.confirmed !== true || typeof result.receiptId !== 'string' || !result.receiptId) {
        return next({ phase: 'unknown', error: '缺少可确认的操作回执' })
      }
      if (result.status === 'saved' && result.reopenedSuccessfully !== true) {
        return next({ phase: 'unknown', error: '保存结果尚未核对' })
      }
      return next({
        artifactState: result.status,
        executionObserved: true,
        receiptId: result.receiptId,
        stillDirty: result.stillDirty,
        error: undefined,
        phase:
          state.phase === 'stopped'
            ? 'stopped'
            : state.stopRequested
              ? 'stopping'
              : result.status,
      })
    }
    case 'runtime.task': {
      const status = event.status ?? ''
      if (!validPillPhases.has(status)) return state
      if (status === 'stopped') return next({ phase: 'stopped', stopRequested: false })
      if (status === 'fencing') return next({ phase: 'stopping', stopRequested: true })
      if (status === 'unknown' || status === 'interrupted') return next({ phase: 'unknown' })
      if (status === 'failed' || status === 'partial') return next({ phase: status })
      if (status === 'completed') {
        return next({
          phase: state.stopRequested
            ? 'stopping'
            : state.artifactState === 'saved'
              ? 'saved'
              : 'completed',
        })
      }
      if (terminalPhases.has(state.phase)) return state
      return next({
        phase: state.stopRequested ? 'stopping' : status === 'queued' ? 'waiting' : 'executing',
      })
    }
    case 'animation.finished':
    default:
      return state
  }
}
