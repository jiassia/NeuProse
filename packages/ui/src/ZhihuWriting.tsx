import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
  useSyncExternalStore,
  type CSSProperties,
  type ReactNode,
} from 'react'
import { createPortal } from 'react-dom'
import { V2Icon } from './v2-sprite'
import type { ZhihuSource, ZhihuStatus } from './zhihu-knowledge'
import {
  MAX_GAP_EVIDENCE_LENGTH,
  MAX_GAP_PASSAGES,
  MAX_GAP_SOURCES,
  orderedWritingReviews,
  questionLink,
  updateWritingReviewsAfterDecision,
  writingVersion,
  type WritingContext,
  type WritingReview,
  type WritingSource,
  type WritingSurface,
  type WritingTask,
} from './zhihu-writing'
import { writingLabels } from './i18n/strings-zhihu-writing'
import {
  candidateMaterialMatch,
  closestPassage,
  draftKeywords,
  newUnverifiedFacts,
  priorityGapPassages,
} from './zhihu-material-match'
import { OwnZhihuFeedback } from './OwnZhihuFeedback'
import { ownFeedbackLabels } from './i18n/strings-zhihu-own-feedback'
import { Dropdown } from './dropdown'
import './zhihu-writing.css'

/*
 * Open state and the dock host are shared per renderer, so a ribbon entry and the
 * status-bar entry toggle the same pane, and the pane can render into the editor
 * layout (ZhihuWritingDock) instead of floating over the page.
 */
const dockStore = {
  open: false,
  host: null as HTMLElement | null,
  listeners: new Set<() => void>(),
  emit() {
    for (const listener of dockStore.listeners) listener()
  },
}
function subscribeDock(listener: () => void) {
  dockStore.listeners.add(listener)
  return () => {
    dockStore.listeners.delete(listener)
  }
}
export function setZhihuWritingOpen(next: boolean | ((open: boolean) => boolean)) {
  const value = typeof next === 'function' ? next(dockStore.open) : next
  if (value === dockStore.open) return
  dockStore.open = value
  dockStore.emit()
}
/** Whether the Zhihu writing pane is open in this renderer. */
export function useZhihuWritingOpen(): boolean {
  return useSyncExternalStore(subscribeDock, () => dockStore.open)
}
/** The writing bridge is only exposed to editors that support Zhihu writing. */
export function zhihuWritingAvailable(): boolean {
  return typeof window !== 'undefined' && !!window.zhihuWriting
}
/** Layout slot for the docked pane: place it where the editor's other side panes live. */
export function ZhihuWritingDock() {
  const ref = useCallback((node: HTMLDivElement | null) => {
    if (node) {
      dockStore.host = node
      dockStore.emit()
    } else if (dockStore.host) {
      dockStore.host = null
      dockStore.emit()
    }
  }, [])
  return <div className="zhihu-writing-dock" ref={ref} />
}

export function ZhihuWriting({ surface, lang }: { surface: WritingSurface; lang: string }) {
  const opened = useZhihuWritingOpen()
  const host = useSyncExternalStore(subscribeDock, () => dockStore.host)
  // `shown` keeps the pane mounted for its exit transition after `opened` goes false.
  const [shown, setShown] = useState(opened)
  if (opened && !shown) setShown(true)
  useEffect(() => {
    if (opened || !shown) return
    const timer = window.setTimeout(() => setShown(false), EXIT_MS)
    return () => window.clearTimeout(timer)
  }, [opened, shown])
  // A new document (remount by key) starts with the pane closed, as before.
  useEffect(() => () => setZhihuWritingOpen(false), [])
  const label = writingLabels(lang)
  if (!window.zhihuWriting) return null
  return (
    <>
      <button
        type="button"
        className={`status-item status-btn zhihu-writing-button${opened ? ' on' : ''}`}
        aria-expanded={opened}
        onClick={() => setZhihuWritingOpen((v) => !v)}
      >
        <V2Icon name="question" size={13} />
        <span>{label.title}</span>
      </button>
      {shown &&
        createPortal(
          <WritingPanel
            surface={surface}
            lang={lang}
            docked={!!host}
            closing={!opened}
            close={() => setZhihuWritingOpen(false)}
          />,
          host ?? document.body,
        )}
    </>
  )
}
const EXIT_MS = 160

function WritingPanel({
  surface,
  lang,
  docked,
  closing,
  close,
}: {
  surface: WritingSurface
  lang: string
  docked: boolean
  closing: boolean
  close(): void
}) {
  const l = writingLabels(lang),
    api = window.zhihuWriting!,
    online = window.zhihuKnowledge
  const [ctx, setCtx] = useState<WritingContext>(),
    [connection, setConnection] = useState<ZhihuStatus>()
  const [error, setError] = useState(''),
    [busy, setBusy] = useState(false)
  const [query, setQuery] = useState(''),
    [qTitle, setTitle] = useState(''),
    [url, setUrl] = useState('')
  const [results, setResults] = useState<ZhihuSource[]>([]),
    [cursor, setCursor] = useState<string>(),
    [empty, setEmpty] = useState(false)
  const [resultLimit, setResultLimit] = useState(5)
  const [sourceTitle, setSourceTitle] = useState(''),
    [excerpt, setExcerpt] = useState(''),
    [sourceUrl, setSourceUrl] = useState('')
  const [address, setAddress] = useState('1'),
    [basis, setBasis] = useState<string[]>([])
  const [passages, setPassages] = useState<string[]>([]),
    [before, setBefore] = useState(''),
    [after, setAfter] = useState('')
  const [evidence, setEvidence] = useState(''),
    [reason, setReason] = useState(''),
    [base, setBase] = useState('')
  const [origin, setOrigin] = useState<'author' | 'model'>('author'),
    [selected, setSelected] = useState<string[]>([])
  const [answerPreview, setAnswerPreview] = useState<{
    revision: number
    originals: string[]
    replacements: string[]
  }>()
  const [usePreview, setUsePreview] = useState(false)
  const [comparison, setComparison] = useState(false),
    [conditions, setConditions] = useState<Record<string, string>>({})
  const [candidate, setCandidate] = useState<ZhihuSource>(),
    [requested, setRequested] = useState<'search' | 'answers'>('search')
  const [proof, setProof] = useState<NonNullable<WritingReview['evidenceState']> | 'auto'>('auto')
  const [gapPlan, setGapPlan] = useState<{ version: string; revision: number; passages: string[] }>()
  const [gapPassages, setGapPassages] = useState<string[]>([])
  const [gapResult, setGapResult] = useState<{ empty: boolean; withheld: boolean }>()
  const [modelPending, setModelPending] = useState<'gap' | 'single' | 'compose'>()
  const [reviewLimit, setReviewLimit] = useState(MAX_GAP_PASSAGES)
  // Presentational only: which workflow steps are expanded, expanded excerpts, lookup in flight.
  const [openSteps, setOpenSteps] = useState<Partial<Record<StepId, boolean>>>({ 1: true, 2: true, 3: true })
  const [expanded, setExpanded] = useState<ReadonlySet<string>>(() => new Set())
  const [lookingUp, setLookingUp] = useState<'search' | 'answers'>()
  const openStep = (...ids: StepId[]) =>
    setOpenSteps((old) => (ids.every((n) => old[n]) ? old : { ...old, ...Object.fromEntries(ids.map((n) => [n, true])) }))
  const toggleExpanded = (key: string) =>
    setExpanded((old) => {
      const next = new Set(old)
      if (!next.delete(key)) next.add(key)
      return next
    })
  const modelRequest = useRef<{ manuscript: string; requestId: string } | null>(null)
  const epoch = useRef(0),
    request = useRef(''),
    alive = useRef(true),
    gate = useRef(false),
    field = useRef<HTMLInputElement>(null)
  const passageEpoch = useRef(0)
  const surfaceRef = useRef(surface)
  surfaceRef.current = surface
  const closeRef = useRef(close)
  closeRef.current = close
  function takePassage(p: string) {
    const version = ++passageEpoch.current
    setBefore(p)
    setAfter(p)
    setReason('')
    setEvidence('')
    setOrigin('author')
    const text = surfaceRef.current.read().text
    setBase('')
    void writingVersion(text).then((v) => {
      if (
        alive.current &&
        version === passageEpoch.current &&
        surfaceRef.current.read().text === text
      )
        setBase(v)
    })
  }
  function readSurface() {
    const list = surfaceRef.current.read().passages.filter((p) => p.length <= 12000)
    setPassages(list)
    setSelected((previous) => previous.filter((p) => list.includes(p)))
    takePassage(list.includes(before) ? before : (list[0] ?? ''))
  }
  const readSurfaceRef = useRef(readSurface)
  readSurfaceRef.current = readSurface
  function showError(e: unknown) {
    setError(
      e instanceof Error
        ? e.message.replace(/^Error invoking remote method (?:'[^']*'|[^:]+): Error: /, '')
        : String(e),
    )
  }
  const cancelRequests = useCallback(() => {
    ++epoch.current
    if (request.current) void online?.cancel(request.current)
    request.current = ''
    const pending = modelRequest.current
    modelRequest.current = null
    if (pending) void api.cancelModelRequest(pending.manuscript, pending.requestId).catch(() => {})
  }, [api, online])
  function stop() {
    cancelRequests()
    setModelPending(undefined)
    setLookingUp(undefined)
    setBusy(false)
    gate.current = false
  }
  useEffect(() => {
    alive.current = true
    void api
      .load()
      .then((state) => {
        if (!alive.current) return
        setCtx(state)
        readSurfaceRef.current()
        setQuery(draftKeywords(surfaceRef.current.read().passages))
        field.current?.focus()
      })
      .catch(showError)
    const refresh = () => {
      void online
        ?.status()
        .then((s) => {
          if (alive.current) setConnection(s)
        })
        .catch(showError)
    }
    refresh()
    window.addEventListener('focus', refresh)
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && (e.target as Element)?.closest('.zhihu-writing-panel')) {
        e.preventDefault()
        closeRef.current()
      }
    }
    window.addEventListener('keydown', escape)
    return () => {
      alive.current = false
      cancelRequests()
      window.removeEventListener('focus', refresh)
      window.removeEventListener('keydown', escape)
    }
  }, [api, online, cancelRequests])
  async function run(action: (current: WritingContext, stamp: number) => Promise<void>) {
    if (gate.current || !ctx) return
    const stamp = ++epoch.current
    gate.current = true
    setBusy(true)
    setError('')
    try {
      await action(ctx, stamp)
    } catch (e) {
      if (alive.current && epoch.current === stamp) showError(e)
    } finally {
      if (alive.current && epoch.current === stamp) {
        request.current = ''
        modelRequest.current = null
        setModelPending(undefined)
        gate.current = false
        setBusy(false)
      }
    }
  }
  function active(stamp: number) {
    return alive.current && epoch.current === stamp
  }
  async function writingModel<T>(
    context: WritingContext, phase: NonNullable<typeof modelPending>, call: (requestId: string) => Promise<T>,
  ) {
    const requestId = crypto.randomUUID()
    modelRequest.current = { manuscript: context.id, requestId }
    setModelPending(phase)
    try {
      return await call(requestId)
    } finally {
      if (modelRequest.current?.requestId === requestId) {
        modelRequest.current = null
        setModelPending(undefined)
      }
    }
  }
  async function persist(c: WritingContext, task: WritingTask) {
    const next = await api.store(c.id, c.revision, task)
    if (alive.current) setCtx(next)
    return next
  }
  const onlineReady = connection?.configured && connection.enabled
  const task = ctx?.task,
    question = task?.question,
    locked = busy || !!ctx?.mirror
  const reviewHistory = question && task ? orderedWritingReviews(task.reviews, question.url) : []
  const questionUrl = question?.url
  useEffect(() => {
    // Choosing a target question unlocks the rest of the workflow: expand the next steps.
    if (questionUrl)
      setOpenSteps((old) => (old[3] && old[4] && old[5] ? old : { ...old, 3: true, 4: true, 5: true }))
  }, [questionUrl])
  const gapSources = task?.sources.filter((source) => basis.includes(source.id)).slice(0, MAX_GAP_SOURCES) ?? []
  const gapEvidence = evidence.slice(0, MAX_GAP_EVIDENCE_LENGTH)
  const comparisonAvailable = (task?.sources.filter(source => basis.includes(source.id) && source.excerpt.trim()).length ?? 0) >= 2
  function chooseBasis(ids: string[]) {
    setBasis(ids)
    if ((task?.sources.filter(source => ids.includes(source.id) && source.excerpt.trim()).length ?? 0) < 2) {
      setComparison(false)
    }
  }
  async function lookup(mode: 'search' | 'answers', next?: string) {
    await run(async (c, stamp) => {
      if (!online || !onlineReady) throw new Error(l.unconfigured)
      request.current = crypto.randomUUID()
      setLookingUp(mode)
      if (mode === 'answers') openStep(2)
      let response: Awaited<ReturnType<typeof online.search>>
      try {
        response =
          mode === 'search'
            ? await online.search(query.trim(), request.current)
            : await online.answers(c.task.question!.url, next, request.current)
      } finally {
        if (active(stamp)) setLookingUp(undefined)
      }
      if (!active(stamp)) return
      if (!response.ok)
        throw new Error(
          l.unavailable +
            ' ' +
            response.error.code +
            (response.error.retryAfterSeconds
              ? ' · ' + response.error.retryAfterSeconds + ' s'
              : ''),
        )
      const items =
        mode === 'search'
          ? response.value.items
              .map((s, i) => ({
                s,
                i,
                score: closestPassage(
                  [s.questionTitle, s.title, s.excerpt].filter(Boolean).join(' '),
                  passages,
                ).score,
              }))
              .sort((a, b) => b.score - a.score || a.i - b.i)
              .map((item) => item.s)
          : response.value.items
      setResults((prev) => (next ? [...prev, ...items] : items))
      setResultLimit((prev) => (next ? prev + items.length : 5))
      setCursor(response.value.nextCursor)
      setRequested(mode)
      setEmpty(response.value.items.length === 0)
    })
  }
  function fromOfficial(s: ZhihuSource): WritingSource {
    const date = s.fields?.PublishTime ?? s.fields?.CreateTime
    return {
      id: crypto.randomUUID(),
      origin: 'official',
      title: s.title || s.questionTitle || s.url || s.kind,
      excerpt: s.excerpt ?? '',
      coverage: s.coverage,
      fetchedAt: s.fetchedAt,
      kind: s.kind,
      ...(s.id ? { remoteId: s.id } : {}),
      ...(typeof date === 'string' || typeof date === 'number'
        ? { publishedAt: String(date) }
        : {}),
      ...(s.url ? { url: s.url } : {}),
      ...(s.author ? { author: s.author } : {}),
    }
  }
  const coverageLabel = (coverage: string) =>
    coverage === 'summary'
      ? l.summary
      : coverage === 'unknown'
        ? l.missing
        : coverage === 'own-comments'
          ? ownFeedbackLabels(lang).heading
          : coverage === 'selected-comments'
            ? l.selectedComments
            : ['page excerpt', 'line excerpt', 'cell range'].includes(coverage) ? l.excerpt : coverage
  function choose() {
    void run(async (c) => {
      const link = questionLink(url)
      if (!link || !qTitle.trim()) throw new Error(l.needLink)
      const official =
        candidate &&
        questionLink(candidate.questionUrl || candidate.url || '') === link &&
        (candidate.questionTitle === qTitle.trim() ||
          (candidate.kind.toLowerCase() === 'question' && candidate.title === qTitle.trim()))
      const sources = [...c.task.sources]
      if (candidate && candidate.url && !sources.some((s) => s.url === candidate.url))
        sources.push(fromOfficial(candidate))
      await persist(c, {
        ...c.task,
        question: { title: qTitle.trim(), url: link, origin: official ? 'official' : 'manual' },
        sources,
      })
      setResults([])
      setCursor(undefined)
      setCandidate(undefined)
      chooseBasis([])
      setEmpty(false)
      setGapPlan(undefined)
      setGapResult(undefined)
      setReviewLimit(MAX_GAP_PASSAGES)
    })
  }
  function addOfficial(s: ZhihuSource) {
    void run(async (c) => {
      if (
        s.url &&
        c.task.sources.some((row) => row.url === s.url && row.excerpt === (s.excerpt ?? ''))
      )
        return
      const source = fromOfficial(s)
      await persist(c, { ...c.task, sources: [...c.task.sources, source] })
    })
  }
  function updateSource(s: WritingSource) {
    void run(async (c) => {
      await persist(c, { ...c.task, sources: [...c.task.sources, s] })
      setExcerpt('')
      setSourceTitle('')
      setSourceUrl('')
    })
  }
  function review(useModel: boolean) {
    void run(async (c, stamp) => {
      if (
        !c.task.question ||
        !before ||
        !base ||
        base !== (await writingVersion(surfaceRef.current.read().text))
      )
        throw new Error(l.stale)
      if (useModel) {
        const target = passageEpoch.current
        const r = await writingModel(c, 'single', requestId => api.suggest(
          c.id,
          before,
          c.task.question!.title,
          c.task.sources.filter((s) => basis.includes(s.id)),
          evidence,
          requestId,
        ))
        if (!active(stamp)) return
        if (
          target !== passageEpoch.current ||
          (await writingVersion(surfaceRef.current.read().text)) !== base
        )
          throw new Error(l.stale)
        setAfter(r.after)
        setReason(r.reason)
        setOrigin('model')
        return
      }
      if (!after.trim() || after.trim() === before || /[\r\n]/.test(after.trim()))
        throw new Error(l.proposed)
      const attached = c.task.sources.filter((s) => basis.includes(s.id))
      const unsupported = newUnverifiedFacts(after, [
        before,
        evidence,
        ...attached.filter((s) => s.origin !== 'official').map((s) => s.excerpt),
      ])
      if (unsupported.length && proof === 'supported')
        throw new Error(l.verify + ' · ' + unsupported.join(', '))
      const proposal: WritingReview = {
        id: crypto.randomUUID(),
        questionUrl: c.task.question.url,
        before,
        after: after.trim(),
        reason,
        basis: [...basis],
        evidence,
        evidenceState: unsupported.length
          ? 'missing'
          : proof !== 'auto'
            ? proof
            : evidence.trim() || attached.some((s) => s.origin !== 'official')
              ? 'supported'
              : attached.length
                ? 'summary'
                : 'missing',
        origin,
        version: base,
        status: 'pending',
      }
      await persist(c, { ...c.task, reviews: [...c.task.reviews, proposal] })
    })
  }
  function planPriorityReview() {
    void run(async (c, stamp) => {
      if (!c.task.question) return
      const original = surfaceRef.current.read()
      const version = await writingVersion(original.text)
      if (!active(stamp) || surfaceRef.current.read().text !== original.text) throw new Error(l.stale)
      const alreadyReviewed = new Set(c.task.reviews.filter(review =>
        review.status === 'pending' && review.questionUrl === c.task.question?.url && review.version === version
      ).map(review => review.before))
      const candidates = priorityGapPassages(c.task.question.title, original.passages, alreadyReviewed)
      setGapPlan({ version, revision: c.revision, passages: candidates })
      setGapPassages(candidates)
      setGapResult(undefined)
    })
  }
  function sendPriorityReview() {
    void run(async (c, stamp) => {
      const original = surfaceRef.current.read()
      if (!gapPlan || !gapPassages.length || c.revision !== gapPlan.revision ||
        gapPassages.some(passage => !original.passages.includes(passage) || !gapPlan.passages.includes(passage)) ||
        (await writingVersion(original.text)) !== gapPlan.version || surfaceRef.current.read().text !== original.text ||
        !active(stamp)
      ) throw new Error(l.stale)
      const response = await writingModel(c, 'gap', requestId => api.reviewGaps(c.id, {
        requestId, revision: c.revision, version: gapPlan.version,
        passages: gapPlan.passages.filter(passage => gapPassages.includes(passage)),
        sourceIds: gapSources.map(source => source.id),
        evidence: gapEvidence,
      }))
      if (!active(stamp)) return
      if (surfaceRef.current.read().text !== original.text) throw new Error(l.stale)
      if (response.reviews.length) {
        await persist(c, { ...c.task, reviews: [...c.task.reviews, ...response.reviews] })
        setGapPlan(undefined)
      }
      setGapResult({ empty: !response.reviews.length, withheld: response.withheld > 0 })
      setReviewLimit(MAX_GAP_PASSAGES)
    })
  }
  function decide(r: WritingReview, status: 'accepted' | 'rejected' | 'restored') {
    void run(async (c, stamp) => {
      const original = surfaceRef.current.read()
      const back = status === 'restored',
        edit = status !== 'rejected'
      const from = back ? r.after : r.before,
        to = back ? r.before : r.after
      const previousVersion = edit ? await writingVersion(original.text) : ''
      if (edit && (!active(stamp) || surfaceRef.current.read().text !== original.text ||
        (status === 'accepted' && r.version !== previousVersion)))
        throw new Error(l.stale)
      if (edit && !surfaceRef.current.replace(from, to)) throw new Error(l.stale)
      const updated = surfaceRef.current.read()
      try {
        const newVersion = edit ? await writingVersion(updated.text) : ''
        if (edit && (!active(stamp) || surfaceRef.current.read().text !== updated.text)) throw new Error(l.stale)
        const reviews = updateWritingReviewsAfterDecision(c.task.reviews, r, status, edit
          ? { previousVersion, currentVersion: newVersion, currentPassages: updated.passages }
          : undefined)
        await persist(c, { ...c.task, reviews })
        if (edit) {
          const p = surfaceRef.current.read().passages
          setPassages(p)
          setSelected((items) =>
            items.map((old) => (old === from ? to : old)).filter((x) => p.includes(x)),
          )
          setBefore(to)
          setAfter(to)
          setBase(newVersion)
        }
      } catch (e) {
        if (edit && active(stamp) && surfaceRef.current.read().text === updated.text &&
          !surfaceRef.current.replace(to, from)) throw new Error(l.stale, { cause: e })
        throw e
      }
    })
  }
  function exportFile(chooseLocation: boolean) {
    void run(async (c) => {
      const current = surfaceRef.current.read().passages
      if (!selected.length || selected.some((p) => !current.includes(p))) throw new Error(l.stale)
      const lines = current.filter((p) => selected.includes(p))
      const refs = comparison && comparisonAvailable
        ? c.task.sources
            .filter((s) => basis.includes(s.id) && s.excerpt)
            .map((s) => ({ id: s.id, condition: conditions[s.id]?.trim() || '' }))
        : []
      if (
        usePreview &&
        (!answerPreview ||
          answerPreview.revision !== c.revision ||
          JSON.stringify(answerPreview.originals) !== JSON.stringify(lines))
      )
        throw new Error(l.stale)
      const result = await api.exportDraft(
        c.id,
        c.revision,
        lines,
        chooseLocation,
        refs,
        usePreview ? answerPreview?.replacements : undefined,
      )
      if (result) setCtx(result)
    })
  }
  const reviewPending = reviewHistory.filter((r) => r.status === 'pending').length
  const stepDone: Record<StepId, boolean> = {
    1: !!question,
    2: !!question,
    3: !!task?.sources.length,
    4: reviewHistory.length > 0 && reviewPending === 0,
    5: !!ctx?.output,
  }
  const stepLocked = (n: StepId) => (n === 4 || n === 5) && !question
  const activeStep = STEPS.find((n) => !stepDone[n] && !stepLocked(n))
  const stepState = (n: StepId): StepState =>
    stepLocked(n) ? 'locked' : stepDone[n] ? 'done' : n === activeStep ? 'active' : 'idle'
  const originLabel = (origin: WritingSource['origin']) =>
    origin === 'official' ? l.originOnline : origin === 'manual' ? l.originManual : l.originFile
  const connectionTone = !connection
    ? undefined
    : !connection.configured
      ? 'warning'
      : !connection.enabled
        ? 'neutral'
        : connection.connection === 'connected'
          ? 'success'
          : 'neutral'
  const connectionText = !connection
    ? ''
    : !connection.configured
      ? l.notConfigured
      : !connection.enabled
        ? l.connDisabled
        : connection.connection === 'connected'
          ? l.connected
          : l.connEnabled
  function openSettings() {
    void online
      ?.openSettings()
      .then(() => online.status())
      .then(setConnection)
      .catch(showError)
  }
  const skeleton = (
    <div className="zw-skeleton" aria-hidden="true">
      {[0, 1].map((n) => (
        <div className="zw-skeleton-card" key={n}>
          <span />
          <span />
          <span />
        </div>
      ))}
    </div>
  )
  const lookupBusy = busy && !!request.current
  const resultList = (mode: 'search' | 'answers') =>
    lookingUp === mode && (requested !== mode || !results.length) ? (
      skeleton
    ) : requested === mode && (
      <>
        {empty && (
          <p role="status" className="zw-note">
            <V2Icon name="info" size={14} />
            <span>{l.noresults}</span>
          </p>
        )}
        {results.length > 0 && (
          <div className="zw-list">
            {results.slice(0, resultLimit).map((s, i) => {
              const match =
                requested === 'search'
                  ? candidateMaterialMatch(
                      s.questionTitle || s.title || s.excerpt?.slice(0, 240) || '',
                      passages,
                    )
                  : undefined
              const key = [s.url, s.id, i].join('|')
              return (
                <article key={key} className="zw-card zw-result" style={stagger(i)}>
                  <b className="zw-card-title">{s.title || s.questionTitle || s.kind}</b>
                  <small className="zw-meta">
                    {l.originOnline} · {coverageLabel(s.coverage)} · {s.fetchedAt}
                  </small>
                  {s.excerpt && (
                    <Excerpt
                      text={s.excerpt}
                      expanded={expanded.has(key)}
                      onToggle={() => toggleExpanded(key)}
                      more={l.showMore}
                      less={l.showLess}
                    />
                  )}
                  {match && (
                    <blockquote className="zw-quote">
                      <small className="zw-quote-label">{l.matchedPassage}</small>
                      <span className="zw-quote-text">{match.passage.slice(0, 160) || l.missing}</span>
                      {match.toVerify.length > 0 && (
                        <small className="zw-meta">
                          {l.materialToVerify} · {match.toVerify.join(' · ')}
                        </small>
                      )}
                      {match.passage && (
                        <button
                          type="button"
                          className={GHOST}
                          onClick={() => {
                            if (!surfaceRef.current.locate(match.passage)) setError(l.stale)
                          }}
                        >
                          <V2Icon name="search" size={13} />
                          {l.locate}
                        </button>
                      )}
                    </blockquote>
                  )}
                  {s.selectedComments?.map(
                    (comment, n) =>
                      comment.excerpt && (
                        <blockquote key={n} className="zw-quote zw-comment">
                          <span className="zw-quote-text">
                            {comment.author} {comment.excerpt}
                          </span>
                          <button
                            type="button"
                            className={GHOST}
                            disabled={locked}
                            onClick={() =>
                              addOfficial({
                                ...s,
                                kind: 'comment',
                                coverage: 'selected-comments',
                                title: comment.author || s.title || s.kind,
                                excerpt: comment.excerpt!,
                                ...(comment.url ? { url: comment.url } : {}),
                              })
                            }
                          >
                            <V2Icon name="plus" size={13} />
                            {l.add}
                          </button>
                        </blockquote>
                      ),
                  )}
                  <div className="zw-actions">
                    {s.url && (
                      <button
                        type="button"
                        className={GHOST}
                        onClick={() => void online?.openExternal?.(s.url!)}
                      >
                        <V2Icon name="external-link" size={13} />
                        {l.open}
                      </button>
                    )}
                    {(s.questionUrl || s.kind.toLowerCase() === 'question') && (
                      <button
                        type="button"
                        className={GHOST}
                        disabled={locked}
                        onClick={() => {
                          setUrl(s.questionUrl || s.url || '')
                          setTitle(
                            s.questionTitle ||
                              (s.kind.toLowerCase() === 'question' ? s.title : '') ||
                              '',
                          )
                          setCandidate(s)
                          openStep(2)
                        }}
                      >
                        <V2Icon name="question" size={13} />
                        {l.question}
                      </button>
                    )}
                    <button
                      type="button"
                      className={GHOST}
                      disabled={locked}
                      onClick={() => addOfficial(s)}
                    >
                      <V2Icon name="plus" size={13} />
                      {l.add}
                    </button>
                  </div>
                </article>
              )
            })}
          </div>
        )}
        {results.length > resultLimit && (
          <button type="button" className={SECONDARY} onClick={() => setResultLimit((n) => n + 5)}>
            {l.more}
          </button>
        )}
        {cursor && requested === 'answers' && resultLimit >= results.length && (
          <button
            type="button"
            className={SECONDARY}
            disabled={locked}
            onClick={() => void lookup('answers', cursor)}
          >
            {l.more}
          </button>
        )}
      </>
    )
  const stepProps = (n: StepId) => ({
    n,
    state: stepState(n),
    open: !!openSteps[n] && !stepLocked(n),
    onToggle: () => setOpenSteps((old) => ({ ...old, [n]: !old[n] })),
    lockedHint: l.stepLocked,
  })
  return (
    <aside
      className={`zhihu-writing-panel${docked ? ' is-docked' : ''}${closing ? ' is-closing' : ''}`}
      aria-label={l.title}
      data-testid="zhihu-writing-panel"
    >
      <header className="zw-head">
        <div className="zw-head-row">
          <h2 className="zw-title">{l.title}</h2>
          {online && connectionTone && (
            <button
              type="button"
              className={`zw-pill is-${connectionTone}`}
              title={l.settings}
              onClick={openSettings}
            >
              <span className="zw-pill-dot" aria-hidden="true" />
              {connectionText}
            </button>
          )}
          <button type="button" className="zw-icon-btn" onClick={close} aria-label={l.close} title={l.close}>
            <V2Icon name="close" size={15} />
          </button>
        </div>
        {ctx && (
          <div className="zw-doc">
            <V2Icon name="file-text" size={14} />
            <span className="zw-doc-name" title={ctx.title}>
              {ctx.title}
            </span>
            {ctx.mirror && (
              <button
                type="button"
                className={GHOST}
                onClick={() =>
                  void run(async (c) => {
                    if (!(await api.openFile(c.id, 'original'))) throw new Error(l.unavailable)
                  })
                }
              >
                <V2Icon name="arrow-left" size={13} />
                {l.original}
              </button>
            )}
          </div>
        )}
        {error && (
          <div role="alert" className="zw-alert">
            <V2Icon name="warning" size={15} />
            <span>{error}</span>
          </div>
        )}
      </header>
      <div className="zw-body">
        {!ctx ? (
          <div className="zw-empty">
            {!error && <span className="zw-spinner" aria-hidden="true" />}
            <p>{l.loading}</p>
            <button
              type="button"
              className={SECONDARY}
              onClick={() => void api.load().then(setCtx).catch(showError)}
            >
              <V2Icon name="refresh" size={13} />
              {l.refresh}
            </button>
          </div>
        ) : (
          <ol className="zw-steps">
            <Step {...stepProps(1)} title={l.lookup}>
              {!onlineReady && (
                <div className="zw-empty zw-empty--inline">
                  <V2Icon name="offline" size={18} />
                  <p>{l.unconfigured}</p>
                  <button type="button" className="zw-link" onClick={openSettings}>
                    {l.settings}
                  </button>
                </div>
              )}
              <label className="zw-field">
                <span className="zw-label">{l.query}</span>
                <input
                  ref={field}
                  className="zw-input"
                  value={query}
                  maxLength={240}
                  onChange={(e) => setQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && !locked && onlineReady && query.trim()) {
                      e.preventDefault()
                      void lookup('search')
                    }
                  }}
                />
              </label>
              <div className="zw-row">
                <button
                  type="button"
                  className={PRIMARY}
                  disabled={locked || !onlineReady || !query.trim()}
                  onClick={() => void lookup('search')}
                >
                  {lookingUp === 'search' ? (
                    <span className="zw-spinner zw-spinner--sm" aria-hidden="true" />
                  ) : (
                    <V2Icon name="search" size={14} />
                  )}
                  {l.search}
                </button>
                {lookupBusy && (
                  <button type="button" className={GHOST_MD} onClick={stop}>
                    {l.cancel}
                  </button>
                )}
              </div>
              {resultList('search')}
            </Step>
            <Step
              {...stepProps(2)}
              title={l.question}
              summary={question?.title}
            >
              {question ? (
                <div className="zw-chosen">
                  <V2Icon name="success" size={16} />
                  <div>
                    <strong>{question.title}</strong>
                    <small className="zw-meta">
                      {question.origin === 'official' ? l.originOnline : l.originManual} ·{' '}
                      {question.url}
                    </small>
                  </div>
                </div>
              ) : (
                <p className="zw-hint">{l.noQuestion}</p>
              )}
              <label className="zw-field">
                <span className="zw-label">{l.titleInput}</span>
                <input
                  className="zw-input"
                  value={qTitle}
                  maxLength={500}
                  onChange={(e) => setTitle(e.target.value)}
                />
              </label>
              <label className="zw-field">
                <span className="zw-label">{l.link}</span>
                <input
                  className="zw-input"
                  value={url}
                  onChange={(e) => setUrl(e.target.value)}
                  placeholder="https://www.zhihu.com/question/…"
                />
              </label>
              <div className="zw-row">
                <button
                  type="button"
                  className={PRIMARY}
                  disabled={locked || !qTitle.trim() || !url}
                  onClick={choose}
                >
                  <V2Icon name="check" size={14} />
                  {l.choose}
                </button>
                {question && (
                  <button
                    type="button"
                    className={SECONDARY}
                    disabled={locked || !onlineReady}
                    onClick={() => void lookup('answers')}
                  >
                    {lookingUp === 'answers' ? (
                      <span className="zw-spinner zw-spinner--sm" aria-hidden="true" />
                    ) : (
                      <V2Icon name="comments" size={14} />
                    )}
                    {l.answers}
                  </button>
                )}
              </div>
              {resultList('answers')}
            </Step>
            <Step
              {...stepProps(3)}
              title={l.sources}
              summary={task?.sources.length ? `${basis.length} / ${task.sources.length}` : undefined}
            >
              {!task?.sources.length ? (
                <div className="zw-empty zw-empty--inline">
                  <V2Icon name="paperclip" size={18} />
                  <p>{l.noSources}</p>
                </div>
              ) : (
                <div className="zw-list">
                  {task.sources.map((s, i) => (
                    <article key={s.id} className="zw-card zw-source" style={stagger(i)}>
                      <div className="zw-source-head">
                        <label className="zw-check">
                          <input
                            type="checkbox"
                            checked={basis.includes(s.id)}
                            onChange={(e) =>
                              chooseBasis(
                                e.target.checked
                                  ? [...basis, s.id]
                                  : basis.filter((id) => id !== s.id),
                              )
                            }
                          />
                          <span className="zw-card-title">{s.title}</span>
                        </label>
                        <button
                          type="button"
                          className="zw-icon-btn zw-icon-btn--sm"
                          aria-label={l.remove}
                          title={l.remove}
                          disabled={locked}
                          onClick={() =>
                            void run(async (c) => {
                              await persist(c, {
                                ...c.task,
                                sources: c.task.sources.filter((x) => x.id !== s.id),
                                reviews: c.task.reviews.map((r) =>
                                  r.basis.includes(s.id)
                                    ? {
                                        ...r,
                                        evidenceState: 'missing',
                                        basis: r.basis.filter((id) => id !== s.id),
                                      }
                                    : r,
                                ),
                              })
                              chooseBasis(basis.filter((id) => id !== s.id))
                            })
                          }
                        >
                          <V2Icon name="trash" size={14} />
                        </button>
                      </div>
                      <div className="zw-meta-row">
                        <span className={`zw-chip is-${s.origin}`}>{originLabel(s.origin)}</span>
                        <small className="zw-meta">
                          {coverageLabel(s.coverage)} · {s.fetchedAt}
                        </small>
                      </div>
                      {s.excerpt && (
                        <Excerpt
                          text={s.excerpt}
                          expanded={expanded.has(s.id)}
                          onToggle={() => toggleExpanded(s.id)}
                          more={l.showMore}
                          less={l.showLess}
                        />
                      )}
                      {[s.author, s.publishedAt, s.anchor, s.url].some(Boolean) && (
                        <small className="zw-meta zw-meta--wrap">
                          {[s.author, s.publishedAt, s.anchor, s.url].filter(Boolean).join(' · ')}
                        </small>
                      )}
                      {(s.url || s.origin === 'attachment') && (
                        <div className="zw-actions">
                          <button
                            type="button"
                            className={GHOST}
                            onClick={() =>
                              void run(async (c) => {
                                if (!(await api.openSource(c.id, s.id)))
                                  throw new Error(l.unavailable)
                              })
                            }
                          >
                            <V2Icon name="external-link" size={13} />
                            {l.open}
                          </button>
                        </div>
                      )}
                    </article>
                  ))}
                </div>
              )}
              <div className="zw-sub">
                <OwnZhihuFeedback lang={lang} disabled={locked} onAdd={addOfficial} />
              </div>
              <details className="zw-disclosure">
                <summary>
                  <V2Icon name="chevron-right" size={13} className="zw-disclosure-chevron" />
                  <span>{l.manual}</span>
                </summary>
                <div className="zw-disclosure-body">
                  <label className="zw-field">
                    <span className="zw-label">{l.sources}</span>
                    <input
                      className="zw-input"
                      value={sourceTitle}
                      onChange={(e) => setSourceTitle(e.target.value)}
                      maxLength={500}
                    />
                  </label>
                  <label className="zw-field">
                    <span className="zw-label">{l.excerpt}</span>
                    <textarea
                      className="zw-input zw-textarea"
                      value={excerpt}
                      maxLength={6000}
                      onChange={(e) => setExcerpt(e.target.value)}
                    />
                  </label>
                  <label className="zw-field">
                    <span className="zw-label">URL</span>
                    <input
                      className="zw-input"
                      value={sourceUrl}
                      onChange={(e) => setSourceUrl(e.target.value)}
                    />
                  </label>
                  <div className="zw-row">
                    <button
                      type="button"
                      className={SECONDARY}
                      disabled={locked || !sourceTitle.trim() || !excerpt.trim()}
                      onClick={() =>
                        updateSource({
                          id: crypto.randomUUID(),
                          origin: 'manual',
                          title: sourceTitle.trim(),
                          excerpt: excerpt.trim(),
                          coverage: l.excerpt,
                          fetchedAt: new Date().toISOString(),
                          ...(sourceUrl ? { url: sourceUrl.trim() } : {}),
                        })
                      }
                    >
                      <V2Icon name="plus" size={14} />
                      {l.add}
                    </button>
                  </div>
                </div>
              </details>
              <div className="zw-inline-field">
                <label className="zw-field">
                  <span className="zw-label">{l.location}</span>
                  <input
                    className="zw-input"
                    value={address}
                    placeholder="1 / Sheet1!A1:D3"
                    onChange={(e) => setAddress(e.target.value)}
                  />
                </label>
                <button
                  type="button"
                  className={SECONDARY}
                  disabled={locked}
                  onClick={() =>
                    void run(async (c) => {
                      const s = await api.attachment(c.id, address)
                      if (s) await persist(c, { ...c.task, sources: [...c.task.sources, s] })
                    })
                  }
                >
                  <V2Icon name="paperclip" size={14} />
                  {l.attachment}
                </button>
              </div>
            </Step>
            <Step
              {...stepProps(4)}
              title={l.gap}
              summary={reviewHistory.length ? `${reviewPending} ${l.pending}` : undefined}
            >
              {question && (
                <>
                  <div className="zw-sub">
                    <div className="zw-row">
                      <button
                        type="button"
                        className={SECONDARY}
                        disabled={locked}
                        onClick={planPriorityReview}
                        data-testid="zhihu-gap-plan"
                      >
                        <V2Icon name="review" size={14} />
                        {l.gapBatch}
                      </button>
                      {modelPending === 'gap' && (
                        <button
                          type="button"
                          className={GHOST_MD}
                          data-testid="zhihu-gap-cancel"
                          onClick={stop}
                        >
                          {l.cancel}
                        </button>
                      )}
                    </div>
                    {modelPending === 'gap' && <ModelWorking text={l.modelWorking} />}
                    {gapPlan && (
                      <div data-testid="zhihu-gap-preview" className="zw-gap">
                        {gapPlan.passages.length ? (
                          <>
                            <p className="zw-hint">{l.gapPlan}</p>
                            <fieldset disabled={locked} aria-label={l.gapBatch} className="zw-checklist">
                              {gapPlan.passages.map((passage) => (
                                <label className="zw-check" key={passage}>
                                  <input
                                    type="checkbox"
                                    checked={gapPassages.includes(passage)}
                                    onChange={(event) => {
                                      const checked = event.currentTarget.checked
                                      setGapPassages((old) =>
                                        checked
                                          ? [...old, passage]
                                          : old.filter((item) => item !== passage),
                                      )
                                    }}
                                  />
                                  <span>{passage}</span>
                                </label>
                              ))}
                            </fieldset>
                            {!!gapSources.length && (
                              <details className="zw-disclosure">
                                <summary>
                                  <V2Icon name="chevron-right" size={13} className="zw-disclosure-chevron" />
                                  <span>{l.sources}</span>
                                </summary>
                                <div className="zw-disclosure-body">
                                  {gapSources.map((source) => (
                                    <p key={source.id} className="zw-small-text">
                                      {source.title.slice(0, 240)} · {source.excerpt.slice(0, 1000)}
                                    </p>
                                  ))}
                                </div>
                              </details>
                            )}
                            {gapEvidence && (
                              <p className="zw-small-text">
                                <strong>{l.evidence}</strong> · {gapEvidence}
                              </p>
                            )}
                            <div className="zw-row">
                              <button
                                type="button"
                                className={PRIMARY}
                                disabled={locked || !gapPassages.length}
                                data-testid="zhihu-gap-send"
                                onClick={sendPriorityReview}
                              >
                                <V2Icon name="send" size={14} />
                                {l.sendGaps}
                              </button>
                            </div>
                          </>
                        ) : (
                          <p role="status" className="zw-note">
                            <V2Icon name="info" size={14} />
                            <span>{l.empty}</span>
                          </p>
                        )}
                      </div>
                    )}
                    {gapResult?.withheld && (
                      <p role="status" className="zw-note">
                        <V2Icon name="info" size={14} />
                        <span>{l.gapWithheld}</span>
                      </p>
                    )}
                    {gapResult?.empty && !gapResult.withheld && (
                      <p role="status" className="zw-note">
                        <V2Icon name="info" size={14} />
                        <span>{l.gapEmpty}</span>
                      </p>
                    )}
                  </div>
                  <div className="zw-sub">
                    <h4 className="zw-sub-title">{l.singleReview}</h4>
                    <div className="zw-field">
                      <span className="zw-label">{l.paragraph}</span>
                      <Dropdown
                        ariaLabel={l.paragraph}
                        disabled={!passages.length}
                        value={before}
                        onPick={(p) => {
                          if (p !== before) takePassage(p)
                        }}
                        options={passages.map((p) => ({ value: p, label: p.slice(0, 100) }))}
                      />
                    </div>
                    {!passages.length && <p className="zw-hint">{l.empty}</p>}
                    <div className="zw-row zw-row--tight">
                      <button
                        type="button"
                        className={GHOST}
                        disabled={!before}
                        onClick={() => {
                          if (!surface.locate(before)) setError(l.stale)
                        }}
                      >
                        <V2Icon name="search" size={13} />
                        {l.locate}
                      </button>
                      <button type="button" className={GHOST} disabled={locked} onClick={readSurface}>
                        <V2Icon name="refresh" size={13} />
                        {l.changed}
                      </button>
                    </div>
                    <label className="zw-field">
                      <span className="zw-label">{l.evidence}</span>
                      <textarea
                        className="zw-input zw-textarea"
                        value={evidence}
                        maxLength={6000}
                        onChange={(e) => setEvidence(e.target.value)}
                      />
                    </label>
                    <div className="zw-field">
                      <span className="zw-label">{l.verify}</span>
                      <Dropdown
                        ariaLabel={l.verify}
                        value={proof}
                        onPick={setProof}
                        options={[
                          { value: 'auto', label: '—' },
                          { value: 'missing', label: l.missing },
                          { value: 'supported', label: l.supported },
                          { value: 'summary', label: l.summary },
                          { value: 'conflict', label: l.conflict },
                        ]}
                      />
                    </div>
                    <div className="zw-row">
                      <button
                        type="button"
                        className={SECONDARY}
                        disabled={locked || !before}
                        onClick={() => review(true)}
                      >
                        <V2Icon name="sparkles" size={14} />
                        {l.model}
                      </button>
                      {modelPending === 'single' && (
                        <button
                          type="button"
                          className={GHOST_MD}
                          data-testid="zhihu-single-cancel"
                          onClick={stop}
                        >
                          {l.cancel}
                        </button>
                      )}
                    </div>
                    {modelPending === 'single' && <ModelWorking text={l.modelWorking} />}
                    <label className="zw-field">
                      <span className="zw-label">{l.reason}</span>
                      <input
                        className="zw-input"
                        value={reason}
                        onChange={(e) => setReason(e.target.value)}
                        maxLength={2000}
                      />
                    </label>
                    <label className="zw-field">
                      <span className="zw-label">{l.proposed}</span>
                      <textarea
                        className="zw-input zw-textarea zw-textarea--tall"
                        value={after}
                        onChange={(e) => {
                          setAfter(e.target.value)
                          setOrigin('author')
                        }}
                        maxLength={12000}
                      />
                    </label>
                    <div className="zw-row">
                      <button
                        type="button"
                        className={PRIMARY}
                        disabled={locked || !base || !after.trim() || after === before}
                        onClick={() => review(false)}
                      >
                        <V2Icon name="track-changes" size={14} />
                        {l.review}
                      </button>
                    </div>
                  </div>
                  <div className="zw-sub">
                    <h4 className="zw-sub-title">
                      {l.revisions}
                      {reviewHistory.length > 0 && <span className="zw-count">{reviewHistory.length}</span>}
                    </h4>
                    {!reviewHistory.length && (
                      <div className="zw-empty zw-empty--inline">
                        <V2Icon name="track-changes" size={18} />
                        <p>{l.noReviews}</p>
                      </div>
                    )}
                    <div className="zw-list">
                      {reviewHistory.slice(0, reviewLimit).map((r, i) => {
                        const reviewSources = task?.sources.filter((s) => r.basis.includes(s.id)) ?? []
                        return (
                          <article
                            key={r.id}
                            data-testid="zhihu-review"
                            className={`zw-card zw-revision is-${r.status}`}
                            style={stagger(i)}
                          >
                            <div className="zw-rev-head">
                              <span className={`zw-tag${r.origin === 'model' ? ' is-model' : ''}`}>
                                {r.origin === 'model' ? (
                                  <V2Icon name="sparkles" size={12} />
                                ) : (
                                  <V2Icon name="pen" size={12} />
                                )}
                                {r.origin === 'model' ? l.modelJudgment : l.authorEdit}
                              </span>
                              <span className={`zw-badge is-${r.status}`}>{l[r.status]}</span>
                            </div>
                            <div className="zw-diff">
                              <p className="zw-diff-line is-del">
                                <del>{r.before}</del>
                              </p>
                              <p className="zw-diff-line is-ins">
                                <ins>{r.after}</ins>
                              </p>
                            </div>
                            {r.reason && <p className="zw-reason">{r.reason}</p>}
                            <small className="zw-meta zw-meta--wrap">
                              <span className={`zw-evidence is-${r.evidenceState || 'missing'}`}>
                                {l[r.evidenceState || 'missing']}
                              </span>
                              {r.evidence ? ` · ${r.evidence}` : ''}
                              {reviewSources.length
                                ? ' · ' + reviewSources.map((s) => s.title).join(' · ')
                                : ''}
                            </small>
                            <div className="zw-actions">
                              <button
                                type="button"
                                className={GHOST}
                                onClick={() => {
                                  if (!surface.locate(r.status === 'accepted' ? r.after : r.before))
                                    setError(l.stale)
                                }}
                              >
                                <V2Icon name="search" size={13} />
                                {l.locate}
                              </button>
                              {!!r.batchId &&
                                reviewSources
                                  .filter((s) => s.url || s.origin === 'attachment')
                                  .map((s) => (
                                    <button
                                      type="button"
                                      key={s.id}
                                      className={GHOST}
                                      disabled={locked}
                                      onClick={() =>
                                        void run(async (c) => {
                                          if (!(await api.openSource(c.id, s.id)))
                                            throw new Error(l.unavailable)
                                        })
                                      }
                                    >
                                      <V2Icon name="external-link" size={13} />
                                      {l.open} · {s.title}
                                    </button>
                                  ))}
                              <span className="zw-actions-spacer" />
                              {r.status === 'pending' && (
                                <>
                                  <button
                                    type="button"
                                    className={SECONDARY_SM}
                                    disabled={locked}
                                    onClick={() => decide(r, 'rejected')}
                                  >
                                    {l.reject}
                                  </button>
                                  <button
                                    type="button"
                                    className={PRIMARY_SM}
                                    disabled={locked}
                                    onClick={() => decide(r, 'accepted')}
                                  >
                                    {l.accept}
                                  </button>
                                </>
                              )}
                              {r.status === 'accepted' && (
                                <button
                                  type="button"
                                  className={SECONDARY_SM}
                                  disabled={locked}
                                  onClick={() => decide(r, 'restored')}
                                >
                                  <V2Icon name="undo" size={13} />
                                  {l.undo}
                                </button>
                              )}
                            </div>
                          </article>
                        )
                      })}
                    </div>
                    {reviewHistory.length > reviewLimit && (
                      <button
                        type="button"
                        className={SECONDARY}
                        data-testid="zhihu-gap-history"
                        onClick={() => setReviewLimit((limit) => limit + MAX_GAP_PASSAGES)}
                      >
                        {l.gapHistory}
                      </button>
                    )}
                  </div>
                </>
              )}
            </Step>
            <Step
              {...stepProps(5)}
              title={l.save}
              summary={ctx.output ? ctx.output.split(/[\\/]/).pop() : undefined}
            >
              {question && (
                <>
                  <fieldset className="zw-checklist zw-checklist--framed">
                    <legend className="zw-label">{l.selection}</legend>
                    {passages.map((p) => (
                      <label className="zw-check" key={p}>
                        <input
                          type="checkbox"
                          checked={selected.includes(p)}
                          onChange={(e) =>
                            setSelected((old) =>
                              e.target.checked ? [...old, p] : old.filter((s) => s !== p),
                            )
                          }
                        />
                        <span>{p}</span>
                      </label>
                    ))}
                  </fieldset>
                  {comparisonAvailable && (
                    <div className="zw-sub">
                      <label className="zw-check">
                        <input
                          type="checkbox"
                          checked={comparison}
                          onChange={(e) => setComparison(e.target.checked)}
                        />
                        <span>{l.compare}</span>
                      </label>
                      {comparison &&
                        task?.sources
                          .filter((s) => basis.includes(s.id) && s.excerpt.trim())
                          .map((s) => (
                            <label key={s.id} className="zw-field">
                              <span className="zw-label">
                                {s.title} · {l.conditions}
                              </span>
                              <input
                                className="zw-input"
                                value={conditions[s.id] || ''}
                                onChange={(e) =>
                                  setConditions({ ...conditions, [s.id]: e.target.value })
                                }
                              />
                            </label>
                          ))}
                    </div>
                  )}
                  <div className="zw-row">
                    <button
                      type="button"
                      className={SECONDARY}
                      disabled={locked || !selected.length}
                      onClick={() =>
                        void run(async (c, stamp) => {
                          const original = surfaceRef.current.read()
                          const lines = original.passages.filter((p) => selected.includes(p))
                          if (lines.length !== selected.length) throw new Error(l.stale)
                          const replacements = await writingModel(c, 'compose', (requestId) =>
                            api.compose(c.id, c.revision, lines, requestId),
                          )
                          if (active(stamp)) {
                            if (surfaceRef.current.read().text !== original.text)
                              throw new Error(l.stale)
                            setAnswerPreview({ revision: c.revision, originals: lines, replacements })
                            setUsePreview(false)
                          }
                        })
                      }
                    >
                      <V2Icon name="sparkles" size={14} />
                      {l.compose}
                    </button>
                    {modelPending === 'compose' && (
                      <button
                        type="button"
                        className={GHOST_MD}
                        data-testid="zhihu-compose-cancel"
                        onClick={stop}
                      >
                        {l.cancel}
                      </button>
                    )}
                  </div>
                  {modelPending === 'compose' && <ModelWorking text={l.modelWorking} />}
                  {answerPreview && (
                    <article className="zw-card zw-preview">
                      {answerPreview.replacements.map((p, i) => (
                        <p key={i}>{p}</p>
                      ))}
                      <label className="zw-check">
                        <input
                          type="checkbox"
                          checked={usePreview}
                          onChange={(e) => setUsePreview(e.target.checked)}
                        />
                        <span>{l.useDraft}</span>
                      </label>
                    </article>
                  )}
                  <div className="zw-save-target">
                    <V2Icon name="folder" size={14} />
                    <small className="zw-meta zw-meta--wrap">{ctx.directory}</small>
                  </div>
                  <div className="zw-row">
                    <button
                      type="button"
                      className={PRIMARY}
                      disabled={locked || !selected.length}
                      onClick={() => exportFile(false)}
                    >
                      <V2Icon name="save" size={14} />
                      {l.save}
                    </button>
                    <button
                      type="button"
                      className={SECONDARY}
                      disabled={locked || !selected.length}
                      onClick={() => exportFile(true)}
                    >
                      {l.saveAs}
                    </button>
                  </div>
                  {ctx.output && (
                    <div className="zw-output">
                      <V2Icon name="success" size={15} />
                      <small className="zw-meta zw-meta--wrap">{ctx.output}</small>
                      <button
                        type="button"
                        className={GHOST}
                        onClick={() =>
                          void run(async (c) => {
                            if (!(await api.openFile(c.id, 'output'))) throw new Error(l.unavailable)
                          })
                        }
                      >
                        <V2Icon name="external-link" size={13} />
                        {l.output}
                      </button>
                    </div>
                  )}
                </>
              )}
            </Step>
          </ol>
        )}
      </div>
    </aside>
  )
}

type StepId = 1 | 2 | 3 | 4 | 5
type StepState = 'done' | 'active' | 'idle' | 'locked'
const STEPS: readonly StepId[] = [1, 2, 3, 4, 5]
const PRIMARY = 'as-v2-btn as-v2-btn--sm is-primary zw-btn'
const PRIMARY_SM = 'as-v2-btn as-v2-btn--sm is-primary zw-btn zw-btn--xs'
const SECONDARY = 'as-v2-btn as-v2-btn--sm zw-btn'
const SECONDARY_SM = 'as-v2-btn as-v2-btn--sm zw-btn zw-btn--xs'
const GHOST = 'as-v2-btn as-v2-btn--sm is-ghost zw-btn zw-btn--ghost'
const GHOST_MD = 'as-v2-btn as-v2-btn--sm is-ghost zw-btn'

function stagger(i: number): CSSProperties {
  return { '--zw-i': Math.min(i, 8) } as CSSProperties
}

function Step({
  n,
  title,
  state,
  open,
  onToggle,
  summary,
  lockedHint,
  children,
}: {
  n: StepId
  title: string
  state: StepState
  open: boolean
  onToggle(): void
  summary?: string | undefined
  lockedHint: string
  children: ReactNode
}) {
  const id = useId()
  return (
    <li className={`zw-step is-${state}${open ? ' is-open' : ''}`}>
      <section className="zw-step-card">
        <h3 className="zw-step-head">
          <button
            type="button"
            className="zw-step-toggle"
            aria-expanded={open}
            aria-controls={id}
            disabled={state === 'locked'}
            onClick={onToggle}
          >
            <span className="zw-step-num">
              <span className="zw-step-digit">{n}</span>
              {state === 'done' && <V2Icon name="check" size={12} strokeWidth={2.6} />}
            </span>
            <span className="zw-step-title">{title}</span>
            <V2Icon name="chevron-down" size={14} className="zw-step-chevron" />
          </button>
        </h3>
        {state === 'locked' ? (
          <p className="zw-step-summary">{lockedHint}</p>
        ) : (
          !open &&
          summary && (
            <p className="zw-step-summary" title={summary}>
              {summary}
            </p>
          )
        )}
        <div className="zw-step-body" id={id}>
          <div className="zw-step-inner">{children}</div>
        </div>
      </section>
    </li>
  )
}

function Excerpt({
  text,
  expanded,
  onToggle,
  more,
  less,
}: {
  text: string
  expanded: boolean
  onToggle(): void
  more: string
  less: string
}) {
  const long = text.length > 90
  return (
    <div className="zw-excerpt-wrap">
      <p className={`zw-excerpt${long && !expanded ? ' is-clamped' : ''}`}>{text}</p>
      {long && (
        <button type="button" className="zw-link zw-link--sm" aria-expanded={expanded} onClick={onToggle}>
          {expanded ? less : more}
        </button>
      )}
    </div>
  )
}

function ModelWorking({ text }: { text: string }) {
  return (
    <p className="zw-working" aria-live="polite">
      <span className="zw-spinner zw-spinner--sm" aria-hidden="true" />
      <span>{text}</span>
    </p>
  )
}
