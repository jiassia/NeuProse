import { useEffect, useRef, useState } from 'react'
import { ownFeedbackLabels } from './i18n/strings-zhihu-own-feedback'
import { writingLabels } from './i18n/strings-zhihu-writing'
import { Dropdown } from './dropdown'
import type { ZhihuFailureCode, ZhihuOwnWork, ZhihuOwnWorks, ZhihuPage, ZhihuResult, ZhihuSource } from './zhihu-knowledge'

export function OwnZhihuFeedback({ lang, disabled, onAdd }: {
  lang: string
  disabled: boolean
  onAdd: (source: ZhihuSource) => void
}) {
  const api = window.zhihuKnowledge
  const labels = ownFeedbackLabels(lang)
  const actions = writingLabels(lang)
  const active = useRef<string | null>(null)
  const [waiting, setWaiting] = useState(false)
  const [works, setWorks] = useState<ZhihuOwnWorks>()
  const [workId, setWorkId] = useState('')
  const [comments, setComments] = useState<ZhihuPage>()
  const [problem, setProblem] = useState<ZhihuFailureCode>()

  useEffect(() => () => {
    active.current = null
    void api?.revokeOwn?.().catch(() => undefined)
  }, [api])

  useEffect(() => {
    if (!disabled) return
    active.current = null
    setWaiting(false)
    setWorks(undefined)
    setWorkId('')
    setComments(undefined)
    setProblem(undefined)
    void api?.revokeOwn?.().catch(() => undefined)
  }, [disabled, api])

  const picked = works?.items.find(item => item.selectionId === workId)
  const selectable = !disabled && !!api?.ownWorks && !!api.ownComments
  const busy = !selectable || waiting

  function cancel() {
    const request = active.current
    active.current = null
    if (request) void api?.cancel(request).catch(() => undefined)
    setWaiting(false)
  }

  function revoke() {
    cancel()
    setWorks(undefined)
    setWorkId('')
    setComments(undefined)
    setProblem(undefined)
    void api?.revokeOwn?.().catch(() => undefined)
  }

  async function request<T>(fetchPage: (requestId: string) => Promise<ZhihuResult<T>>, apply: (response: T) => void) {
    if (!selectable || active.current) return
    const requestId = crypto.randomUUID()
    active.current = requestId
    setWaiting(true)
    setProblem(undefined)
    try {
      const reply = await fetchPage(requestId)
      if (active.current !== requestId) return
      if (reply.ok) apply(reply.value)
      else if (reply.error.code !== 'cancelled') setProblem(reply.error.code)
    } catch {
      if (active.current === requestId) setProblem('unavailable')
    } finally {
      if (active.current === requestId) {
        active.current = null
        setWaiting(false)
      }
    }
  }

  function readWorks(cursor?: string) {
    if (!api) return
    if (cursor === undefined) {
      setWorks(undefined)
      setWorkId('')
      setComments(undefined)
    }
    void request(id => api.ownWorks(cursor, id), page => {
      setWorks(prior => cursor && prior ? { ...page, items: [...prior.items, ...page.items] } : page)
    })
  }

  function readComments(work: ZhihuOwnWork, cursor?: string) {
    if (!api) return
    void request(id => api.ownComments(work.selectionId, cursor, id), page => {
      setComments(prior => cursor && prior ? { ...page, items: [...prior.items, ...page.items] } : page)
    })
  }

  return <section aria-label={labels.heading} data-testid="zhihu-own-feedback">
    <h3>{labels.heading}</h3>
    <p>{labels.description}</p>
    <button type="button" disabled={busy} onClick={() => readWorks()}>{labels.list}</button>
    {(waiting || works) && <button type="button" onClick={revoke}>{labels.clear}</button>}
    {waiting && <button type="button" onClick={cancel}>{actions.cancel}</button>}
    {problem && <p role="alert">{actions.unavailable} <bdi>({problem})</bdi></p>}
    {works && <>
      {!works.items.length && <p>{labels.emptyWorks}</p>}
      {works.items.length > 0 && <Dropdown ariaLabel={labels.list} value={workId} disabled={busy} onPick={id => {
        if (id === workId) return
        setWorkId(id)
        setComments(undefined)
        setProblem(undefined)
      }} options={[
        { value: '', label: labels.list, disabled: true },
        ...works.items.map(item => ({ value: item.selectionId, label: item.title ?? item.url })),
      ]} />}
      {works.nextCursor
        ? <button type="button" disabled={busy} onClick={() => readWorks(works.nextCursor)}>{actions.more}</button>
        : !works.complete && <p role="status">{labels.partial}</p>}
    </>}
    {picked && <button type="button" disabled={busy} onClick={() => readComments(picked)}>{labels.comments}</button>}
    {comments && <>
      {!comments.items.length && <p>{labels.emptyComments}</p>}
      {comments.items.map((source, index) => <article key={`${source.id ?? 'comment'}-${index}`}>
        <small>{source.title ?? picked?.title ?? picked?.url}</small>
        {source.author && <small>{source.author}</small>}
        {source.excerpt && <p>{source.excerpt}</p>}
        {source.url && api?.openExternal && <button type="button" onClick={() => void api.openExternal?.(source.url!)}>
          {actions.open}
        </button>}
        <button type="button" disabled={busy} onClick={() => onAdd(source)}>{actions.add}</button>
      </article>)}
      {picked && comments.nextCursor
        ? <button type="button" disabled={busy} onClick={() => readComments(picked, comments.nextCursor)}>{actions.more}</button>
        : !comments.complete && <p role="status">{labels.partial}</p>}
    </>}
  </section>
}
