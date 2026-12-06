import { useCallback, useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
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
import './zhihu-writing.css'

export function ZhihuWriting({ surface, lang }: { surface: WritingSurface; lang: string }) {
  const [opened, setOpened] = useState(false)
  const label = writingLabels(lang)
  if (!window.zhihuWriting) return null
  return (
    <>
      <button
        type="button"
        className="status-item status-btn zhihu-writing-button"
        aria-expanded={opened}
        onClick={() => setOpened((v) => !v)}
      >
        {label.title}
      </button>
      {opened &&
        createPortal(
          <WritingPanel surface={surface} lang={lang} close={() => setOpened(false)} />,
          document.body,
        )}
    </>
  )
}

function WritingPanel({
  surface,
  lang,
  close,
}: {
  surface: WritingSurface
  lang: string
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
        ? e.message.replace(/^Error invoking remote method [^:]+: Error: /, '')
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
      const response =
        mode === 'search'
          ? await online.search(query.trim(), request.current)
          : await online.answers(c.task.question!.url, next, request.current)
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
  return (
    <aside className="zhihu-writing-panel" aria-label={l.title} data-testid="zhihu-writing-panel">
      <header>
        <h2>{l.title}</h2>
        <button onClick={close} aria-label={l.close}>
          ×
        </button>
      </header>
      {ctx && (
        <div className="zhihu-writing-target">
          {ctx.title}
          {ctx.mirror && (
            <button
              onClick={() =>
                void run(async (c) => {
                  if (!(await api.openFile(c.id, 'original'))) throw new Error(l.unavailable)
                })
              }
            >
              {l.original}
            </button>
          )}
        </div>
      )}
      {error && <p role="alert">{error}</p>}
      {!ctx ? (
        <button onClick={() => void api.load().then(setCtx).catch(showError)}>{l.refresh}</button>
      ) : (
        <>
          <section>
            <h3>{l.lookup}</h3>
            {!onlineReady && <p>{l.unconfigured}</p>}
            <button
              onClick={() =>
                void online
                  ?.openSettings()
                  .then(() => online.status())
                  .then(setConnection)
                  .catch(showError)
              }
            >
              {l.settings}
            </button>
            <label>
              {l.query}
              <input
                ref={field}
                value={query}
                maxLength={240}
                onChange={(e) => setQuery(e.target.value)}
              />
            </label>
            <button
              disabled={locked || !onlineReady || !query.trim()}
              onClick={() => void lookup('search')}
            >
              {l.search}
            </button>
            {busy && request.current && <button onClick={stop}>{l.cancel}</button>}
            {empty && <p role="status">{l.noresults}</p>}
            {results.slice(0, resultLimit).map((s, i) => {
              const match = requested === 'search'
                ? candidateMaterialMatch(s.questionTitle || s.title || s.excerpt?.slice(0, 240) || '', passages)
                : undefined
              return (
              <article key={[s.url, s.id, i].join('|')}>
                <b>{s.title || s.questionTitle || s.kind}</b>
                <small>
                  {l.originOnline} · {coverageLabel(s.coverage)} · {s.fetchedAt}
                </small>
                {s.excerpt && <p>{s.excerpt}</p>}
                {s.url && (
                  <button onClick={() => void online?.openExternal?.(s.url!)}>{l.open}</button>
                )}
                {match && <>
                  <small>{l.matchedPassage} · {match.passage.slice(0, 160) || l.missing}</small>
                  {match.toVerify.length > 0 && <small>{l.materialToVerify} · {match.toVerify.join(' · ')}</small>}
                  {match.passage && <button type="button" onClick={() => {
                    if (!surfaceRef.current.locate(match.passage)) setError(l.stale)
                  }}>{l.locate}</button>}
                </>}
                {s.selectedComments?.map(
                  (comment, n) =>
                    comment.excerpt && (
                      <blockquote key={n}>
                        {comment.author} {comment.excerpt}
                        <button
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
                          {l.add}
                        </button>
                      </blockquote>
                    ),
                )}
                {(s.questionUrl || s.kind.toLowerCase() === 'question') && (
                  <button
                    disabled={locked}
                    onClick={() => {
                      setUrl(s.questionUrl || s.url || '')
                      setTitle(
                        s.questionTitle ||
                          (s.kind.toLowerCase() === 'question' ? s.title : '') ||
                          '',
                      )
                      setCandidate(s)
                    }}
                  >
                    {l.question}
                  </button>
                )}
                <button disabled={locked} onClick={() => addOfficial(s)}>
                  {l.add}
                </button>
              </article>
              )
            })}
            {results.length > resultLimit && (
              <button onClick={() => setResultLimit((n) => n + 5)}>{l.more}</button>
            )}
            {cursor && requested === 'answers' && resultLimit >= results.length && (
              <button disabled={locked} onClick={() => void lookup('answers', cursor)}>
                {l.more}
              </button>
            )}
          </section>
          <section>
            <h3>{l.question}</h3>
            {question && (
              <p>
                <strong>{question.title}</strong>
                <small>
                  {question.origin === 'official' ? l.originOnline : l.originManual} ·{' '}
                  {question.url}
                </small>
              </p>
            )}
            <label>
              {l.titleInput}
              <input value={qTitle} maxLength={500} onChange={(e) => setTitle(e.target.value)} />
            </label>
            <label>
              {l.link}
              <input
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                placeholder="https://www.zhihu.com/question/…"
              />
            </label>
            <button disabled={locked || !qTitle.trim() || !url} onClick={choose}>
              {l.choose}
            </button>
            {question && (
              <button disabled={locked || !onlineReady} onClick={() => void lookup('answers')}>
                {l.answers}
              </button>
            )}
          </section>
          <section>
            <h3>{l.sources}</h3>
            {task?.sources.map((s) => (
              <article key={s.id}>
                <label className="zhihu-check">
                  <input
                    type="checkbox"
                    checked={basis.includes(s.id)}
                    onChange={(e) => chooseBasis(e.target.checked ? [...basis, s.id] : basis.filter(id => id !== s.id))}
                  />
                  {s.title}
                </label>
                <small>
                  {s.origin === 'official'
                    ? l.originOnline
                    : s.origin === 'manual'
                      ? l.originManual
                      : l.originFile}{' '}
                  · {coverageLabel(s.coverage)} · {s.fetchedAt}
                </small>
                <p>{s.excerpt}</p>
                <small>
                  {[s.author, s.publishedAt, s.anchor, s.url].filter(Boolean).join(' · ')}
                </small>
                {(s.url || s.origin === 'attachment') && (
                  <button
                    onClick={() =>
                      void run(async (c) => {
                        if (!(await api.openSource(c.id, s.id))) throw new Error(l.unavailable)
                      })
                    }
                  >
                    {l.open}
                  </button>
                )}
                <button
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
                      chooseBasis(basis.filter(id => id !== s.id))
                    })
                  }
                >
                  {l.remove}
                </button>
              </article>
            ))}
            <OwnZhihuFeedback lang={lang} disabled={locked} onAdd={addOfficial} />
            <details>
              <summary>{l.manual}</summary>
              <label>
                {l.sources}
                <input
                  value={sourceTitle}
                  onChange={(e) => setSourceTitle(e.target.value)}
                  maxLength={500}
                />
              </label>
              <label>
                {l.excerpt}
                <textarea
                  value={excerpt}
                  maxLength={6000}
                  onChange={(e) => setExcerpt(e.target.value)}
                />
              </label>
              <label>
                URL
                <input value={sourceUrl} onChange={(e) => setSourceUrl(e.target.value)} />
              </label>
              <button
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
                {l.add}
              </button>
            </details>
            <label>
              {l.location}
              <input
                value={address}
                placeholder="1 / Sheet1!A1:D3"
                onChange={(e) => setAddress(e.target.value)}
              />
            </label>
            <button
              disabled={locked}
              onClick={() =>
                void run(async (c) => {
                  const s = await api.attachment(c.id, address)
                  if (s) await persist(c, { ...c.task, sources: [...c.task.sources, s] })
                })
              }
            >
              {l.attachment}
            </button>
          </section>
          {question && (
            <>
              <section>
                <h3>{l.gap}</h3>
                <button type="button" disabled={locked} onClick={planPriorityReview}
                  data-testid="zhihu-gap-plan">{l.gapBatch}</button>
                {gapPlan && <div data-testid="zhihu-gap-preview">
                  {gapPlan.passages.length ? <>
                    <p>{l.gapPlan}</p>
                    <fieldset disabled={locked} aria-label={l.gapBatch}>
                      {gapPlan.passages.map(passage => <label className="zhihu-check" key={passage}>
                        <input type="checkbox" checked={gapPassages.includes(passage)} onChange={(event) => {
                          const checked = event.currentTarget.checked
                          setGapPassages(old => checked ? [...old, passage] : old.filter(item => item !== passage))
                        }} />
                        {passage}
                      </label>)}
                    </fieldset>
                    {!!gapSources.length && <details><summary>{l.sources}</summary>
                      {gapSources.map(source => <p key={source.id}>{source.title.slice(0, 240)} · {source.excerpt.slice(0, 1000)}</p>)}
                    </details>}
                    {gapEvidence && <p><strong>{l.evidence}</strong> · {gapEvidence}</p>}
                    <button type="button" disabled={locked || !gapPassages.length} data-testid="zhihu-gap-send"
                      onClick={sendPriorityReview}>{l.sendGaps}</button>
                  </> : <p role="status">{l.empty}</p>}
                </div>}
                {modelPending === 'gap' && <button type="button" data-testid="zhihu-gap-cancel" onClick={stop}>{l.cancel}</button>}
                {gapResult?.withheld && <p role="status">{l.gapWithheld}</p>}
                {gapResult?.empty && !gapResult.withheld && <p role="status">{l.gapEmpty}</p>}
                <label>
                  {l.paragraph}
                  <select
                    aria-label={l.paragraph}
                    value={before}
                    onChange={(e) => takePassage(e.target.value)}
                  >
                    {passages.map((p) => (
                      <option key={p} value={p}>
                        {p.slice(0, 100)}
                      </option>
                    ))}
                  </select>
                </label>
                {!passages.length && <p>{l.empty}</p>}
                <button
                  disabled={!before}
                  onClick={() => {
                    if (!surface.locate(before)) setError(l.stale)
                  }}
                >
                  {l.locate}
                </button>
                <button disabled={locked} onClick={readSurface}>
                  {l.changed}
                </button>
                <label>
                  {l.evidence}
                  <textarea
                    value={evidence}
                    maxLength={6000}
                    onChange={(e) => setEvidence(e.target.value)}
                  />
                </label>
                <label>
                  {l.verify}
                  <select
                    aria-label={l.verify}
                    value={proof}
                    onChange={(e) => setProof(e.target.value as typeof proof)}
                  >
                    <option value="auto">—</option>
                    <option value="missing">{l.missing}</option>
                    <option value="supported">{l.supported}</option>
                    <option value="summary">{l.summary}</option>
                    <option value="conflict">{l.conflict}</option>
                  </select>
                </label>
                <button disabled={locked || !before} onClick={() => review(true)}>
                  {l.model}
                </button>
                {modelPending === 'single' && <button type="button" data-testid="zhihu-single-cancel" onClick={stop}>{l.cancel}</button>}
                <label>
                  {l.reason}
                  <input
                    value={reason}
                    onChange={(e) => setReason(e.target.value)}
                    maxLength={2000}
                  />
                </label>
                <label>
                  {l.proposed}
                  <textarea
                    value={after}
                    onChange={(e) => {
                      setAfter(e.target.value)
                      setOrigin('author')
                    }}
                    maxLength={12000}
                  />
                </label>
                <button
                  disabled={locked || !base || !after.trim() || after === before}
                  onClick={() => review(false)}
                >
                  {l.review}
                </button>
                {reviewHistory
                  .slice(0, reviewLimit)
                  .map((r) => (
                    <article key={r.id} data-testid="zhihu-review">
                      <strong>
                        {r.origin === 'model' ? l.modelJudgment : l.authorEdit} · {l[r.status]}
                      </strong>
                      <p>
                        <del>{r.before}</del>
                      </p>
                      <p>
                        <ins>{r.after}</ins>
                      </p>
                      <p>{r.reason}</p>
                      <small>
                        {l[r.evidenceState || 'missing']} · {r.evidence}{' '}
                        {task?.sources
                          .filter((s) => r.basis.includes(s.id))
                          .map((s) => s.title)
                          .join(' · ')}
                      </small>
                      {!!r.batchId && task?.sources.filter(s => r.basis.includes(s.id) && (s.url || s.origin === 'attachment'))
                        .map(s => <button type="button" key={s.id} disabled={locked} onClick={() => void run(async c => {
                          if (!(await api.openSource(c.id, s.id))) throw new Error(l.unavailable)
                        })}>{l.open} · {s.title}</button>)}
                      <button
                        onClick={() => {
                          if (!surface.locate(r.status === 'accepted' ? r.after : r.before))
                            setError(l.stale)
                        }}
                      >
                        {l.locate}
                      </button>
                      {r.status === 'pending' && (
                        <>
                          <button disabled={locked} onClick={() => decide(r, 'accepted')}>
                            {l.accept}
                          </button>
                          <button disabled={locked} onClick={() => decide(r, 'rejected')}>
                            {l.reject}
                          </button>
                        </>
                      )}
                      {r.status === 'accepted' && (
                        <button disabled={locked} onClick={() => decide(r, 'restored')}>
                          {l.undo}
                        </button>
                      )}
                    </article>
                  ))}
                {reviewHistory.length > reviewLimit && <button type="button" data-testid="zhihu-gap-history"
                  onClick={() => setReviewLimit(limit => limit + MAX_GAP_PASSAGES)}>{l.gapHistory}</button>}
              </section>
              <section>
                <h3>{l.save}</h3>
                <fieldset>
                  <legend>{l.selection}</legend>
                  {passages.map((p) => (
                    <label className="zhihu-check" key={p}>
                      <input
                        type="checkbox"
                        checked={selected.includes(p)}
                        onChange={(e) =>
                          setSelected((old) =>
                            e.target.checked ? [...old, p] : old.filter((s) => s !== p),
                          )
                        }
                      />
                      {p}
                    </label>
                  ))}
                </fieldset>
                {comparisonAvailable && (
                  <>
                    <label className="zhihu-check">
                      <input
                        type="checkbox"
                        checked={comparison}
                        onChange={(e) => setComparison(e.target.checked)}
                      />
                      {l.compare}
                    </label>
                    {comparison &&
                      task?.sources
                        .filter((s) => basis.includes(s.id) && s.excerpt.trim())
                        .map((s) => (
                          <label key={s.id}>
                            {s.title} · {l.conditions}
                            <input
                              value={conditions[s.id] || ''}
                              onChange={(e) =>
                                setConditions({ ...conditions, [s.id]: e.target.value })
                              }
                            />
                          </label>
                        ))}
                  </>
                )}
                <small>{ctx.directory}</small>
                <button
                  disabled={locked || !selected.length}
                  onClick={() =>
                    void run(async (c, stamp) => {
                      const original = surfaceRef.current.read()
                      const lines = original.passages.filter((p) => selected.includes(p))
                      if (lines.length !== selected.length) throw new Error(l.stale)
                      const replacements = await writingModel(c, 'compose', requestId =>
                        api.compose(c.id, c.revision, lines, requestId))
                      if (active(stamp)) {
                        if (surfaceRef.current.read().text !== original.text) throw new Error(l.stale)
                        setAnswerPreview({ revision: c.revision, originals: lines, replacements })
                        setUsePreview(false)
                      }
                    })
                  }
                >
                  {l.compose}
                </button>
                {modelPending === 'compose' && <button type="button" data-testid="zhihu-compose-cancel" onClick={stop}>{l.cancel}</button>}
                {answerPreview && (
                  <article>
                    {answerPreview.replacements.map((p, i) => (
                      <p key={i}>{p}</p>
                    ))}
                    <label className="zhihu-check">
                      <input
                        type="checkbox"
                        checked={usePreview}
                        onChange={(e) => setUsePreview(e.target.checked)}
                      />
                      {l.useDraft}
                    </label>
                  </article>
                )}
                <button disabled={locked || !selected.length} onClick={() => exportFile(false)}>
                  {l.save}
                </button>
                <button disabled={locked || !selected.length} onClick={() => exportFile(true)}>
                  {l.saveAs}
                </button>
                {ctx.output && (
                  <p>
                    <small>{ctx.output}</small>
                    <button
                      onClick={() =>
                        void run(async (c) => {
                          if (!(await api.openFile(c.id, 'output'))) throw new Error(l.unavailable)
                        })
                      }
                    >
                      {l.output}
                    </button>
                  </p>
                )}
              </section>
            </>
          )}
        </>
      )}
    </aside>
  )
}
