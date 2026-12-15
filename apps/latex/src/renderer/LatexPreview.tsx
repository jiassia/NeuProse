import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, MouseEvent, ReactNode, RefObject } from 'react'
import type { Lang } from '@neuprose/i18n'
import { Dropdown, V2Icon } from '@neuprose/ui'
import { getDocument, GlobalWorkerOptions, PDFWorker, TextLayer } from 'pdfjs-dist/legacy/build/pdf.mjs'
import type { PageViewport, PDFDocumentLoadingTask, PDFDocumentProxy, PDFPageProxy, RenderTask } from 'pdfjs-dist'
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url'
import './latex-preview.css'

GlobalWorkerOptions.workerSrc = workerUrl

export interface LatexPreviewDocument {
  buildId: string
  bytes: Uint8Array | ArrayBuffer
  hasSynctex?: boolean
}

export interface LatexPreviewSyncPosition {
  buildId: string
  page: number
  x: number
  y: number
  box?: { left: number; top: number; right: number; bottom: number }
}

export interface LatexPreviewSyncTarget extends LatexPreviewSyncPosition { companions?: readonly LatexPreviewSyncPosition[] }

export interface LatexPreviewProps {
  headerControls?: ReactNode
  layoutAction?: ReactNode
  document: LatexPreviewDocument | null
  compiling: boolean
  lang: Lang
  onExport?: (buildId: string) => void
  onDisplayed?: (buildId: string | null) => void
  syncTarget?: LatexPreviewSyncTarget | null
  syncStatus?: string | undefined
  syncReady?: boolean | undefined
  onSyncInverse?: (position: LatexPreviewSyncPosition) => void
}

interface PageSize {
  width: number
  height: number
  userUnit: number
}

interface LoadedDocument {
  buildId: string
  task: PDFDocumentLoadingTask
  pdf: PDFDocumentProxy
  sizes: PageSize[]
}

interface ScrollAnchor {
  page: number
  fraction: number
  horizontal: number
}

interface SyncMarker {
  target: LatexPreviewSyncPosition
  left: number
  top: number
  width?: number
  height?: number
  scrollX: number
  scrollY: number
}

type Zoom = number | 'fit' | 'page'
interface TextMatch { page: number; first: number; last: number }
interface SearchResult { build: LoadedDocument; query: string; matches: TextMatch[]; partial: boolean }
interface MarkerSource { id: number; target: LatexPreviewSyncTarget; pdfPage: PDFPageProxy }

const ZOOM_PRESETS = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3]
const MIN_SCALE = 0.25
const MAX_SCALE = 3
const PAGE_PADDING = 48
const MAX_RENDER_PIXELS = 16_000_000
const SYNC_MARKER_MS = 2300
// 同步高亮色带的柔和边距与最小可读尺寸（未旋转 PDF bp）
const SYNC_BOX_PAD_X = 6
const SYNC_BOX_PAD_Y = 3
const SYNC_BOX_MIN_WIDTH = 40
const SYNC_BOX_MIN_HEIGHT = 14
const DEFAULT_PAGE: PageSize = { width: 595, height: 842, userUnit: 1 }
const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value))
const syncUsesMeta = typeof navigator !== 'undefined' && navigator.platform.toLowerCase().includes('mac')
const syncModifier = syncUsesMeta ? '⌘' : 'Ctrl'

const previewSearchLabels = {
  en: {
    zoom: 'Zoom level', fitPage: 'Fit page', rotate: 'Rotate clockwise', search: 'Search PDF', closeSearch: 'Close search',
    previousMatch: 'Previous match', nextMatch: 'Next match', searching: 'Searching…', missing: 'No matches', partial: 'Some pages could not be searched',
    match: (index: number, count: number) => `${index} of ${count} matches`,
  },
  zh: {
    zoom: '缩放级别', fitPage: '适合整页', rotate: '顺时针旋转', search: '搜索 PDF', closeSearch: '关闭搜索',
    previousMatch: '上一个匹配项', nextMatch: '下一个匹配项', searching: '正在搜索…', missing: '没有匹配项', partial: '部分页面无法搜索',
    match: (index: number, count: number) => `第 ${index} 项，共 ${count} 项`,
  },
  'zh-TW': {
    zoom: '縮放比例', fitPage: '符合整頁', rotate: '順時針旋轉', search: '搜尋 PDF', closeSearch: '關閉搜尋',
    previousMatch: '上一個符合項目', nextMatch: '下一個符合項目', searching: '正在搜尋…', missing: '沒有符合項目', partial: '部分頁面無法搜尋',
    match: (index: number, count: number) => `第 ${index} 項，共 ${count} 項`,
  },
}

function labelsFor(lang: Lang) {
  if (lang === 'zh') return {
    title: 'PDF 预览', empty: '编译成功后，PDF 将显示在这里。', compiling: '正在编译…', compilingPrevious: '正在编译，保留上次预览…',
    opening: '正在载入 PDF…', failed: '无法载入新的 PDF。', previous: '继续显示上次预览。', pageFailed: '此页无法显示',
    previousPage: '上一页', nextPage: '下一页', pageNumber: '页码', zoomOut: '缩小', zoomIn: '放大', fitWidth: '适合宽度', export: '导出 PDF',
    syncHint: `${syncModifier} + 点击跳到源码`, ...previewSearchLabels.zh,
  }
  if (lang === 'zh-TW') return {
    title: 'PDF 預覽', empty: '編譯成功後，PDF 將顯示在這裡。', compiling: '正在編譯…', compilingPrevious: '正在編譯，保留上次預覽…',
    opening: '正在載入 PDF…', failed: '無法載入新的 PDF。', previous: '繼續顯示上次預覽。', pageFailed: '此頁無法顯示',
    previousPage: '上一頁', nextPage: '下一頁', pageNumber: '頁碼', zoomOut: '縮小', zoomIn: '放大', fitWidth: '符合寬度', export: '匯出 PDF',
    syncHint: `${syncModifier} + 點擊跳至原始碼`, ...previewSearchLabels['zh-TW'],
  }
  return {
    title: 'PDF preview', empty: 'The PDF will appear here after a successful build.', compiling: 'Compiling…', compilingPrevious: 'Compiling; showing the previous preview…',
    opening: 'Loading PDF…', failed: 'The new PDF could not be loaded.', previous: 'The previous preview remains available.', pageFailed: 'This page could not be displayed',
    previousPage: 'Previous page', nextPage: 'Next page', pageNumber: 'Page number', zoomOut: 'Zoom out', zoomIn: 'Zoom in', fitWidth: 'Fit width', export: 'Export PDF',
    syncHint: `${syncModifier}+click to jump to source`, ...previewSearchLabels.en,
  }
}

function rotatedViewport(page: PDFPageProxy, scale: number, quarterTurns: number): PageViewport {
  return page.getViewport({ scale, rotation: ((page.rotate || 0) + quarterTurns * 90) % 360 })
}

function normalizeSearch(value: string): string {
  return value.normalize('NFKC').toLowerCase().replace(/\s+/gu, ' ')
}

function pageMatches(items: Array<{ str: string; hasEOL: boolean }>, page: number, query: string): TextMatch[] {
  let text = ''
  const indices: number[] = []
  function add(part: string, index: number) {
    if (text.endsWith(' ') && part.startsWith(' ')) part = part.slice(1)
    text += part
    for (let character = 0; character < part.length; character++) indices.push(index)
  }
  items.forEach((item, index) => {
    add(normalizeSearch(item.str), index)
    if (item.hasEOL) add(' ', index)
  })
  const matches: TextMatch[] = []
  for (let index = text.indexOf(query); index >= 0; index = text.indexOf(query, index + query.length)) {
    matches.push({ page, first: indices[index]!, last: indices[index + query.length - 1]! })
  }
  return matches
}

function syncMarkerFor(viewport: PageViewport, target: LatexPreviewSyncPosition): SyncMarker | null {
  const [viewLeft, , , viewTop] = viewport.viewBox
  const box = target.box
  if (
    box &&
    Number.isFinite(box.left) &&
    Number.isFinite(box.top) &&
    Number.isFinite(box.right) &&
    Number.isFinite(box.bottom) &&
    box.right >= box.left &&
    box.bottom >= box.top
  ) {
    // 先在未旋转 PDF 坐标系下扩展边距并保证最小可读尺寸，再转换至视口坐标统一适配 0/90/180/270 度旋转
    const rawLeft = Math.max(0, box.left - SYNC_BOX_PAD_X)
    const rawTop = Math.max(0, box.top - SYNC_BOX_PAD_Y)
    const rawRight = Math.max(rawLeft + SYNC_BOX_MIN_WIDTH, box.right + SYNC_BOX_PAD_X)
    const rawBottom = Math.max(rawTop + SYNC_BOX_MIN_HEIGHT, box.bottom + SYNC_BOX_PAD_Y)
    const [vx1, vy1] = viewport.convertToViewportPoint(
      viewLeft! + rawLeft / viewport.userUnit,
      viewTop! - rawTop / viewport.userUnit,
    )
    const [vx2, vy2] = viewport.convertToViewportPoint(
      viewLeft! + rawRight / viewport.userUnit,
      viewTop! - rawBottom / viewport.userUnit,
    )
    const nx1 = vx1! / viewport.width
    const ny1 = vy1! / viewport.height
    const nx2 = vx2! / viewport.width
    const ny2 = vy2! / viewport.height
    if (![nx1, ny1, nx2, ny2].every(Number.isFinite)) return null
    const minX = clamp(Math.min(nx1, nx2), 0, 1)
    const maxX = clamp(Math.max(nx1, nx2), 0, 1)
    const minY = clamp(Math.min(ny1, ny2), 0, 1)
    const maxY = clamp(Math.max(ny1, ny2), 0, 1)
    const width = maxX - minX
    const height = maxY - minY
    return {
      target,
      left: minX,
      top: minY,
      width,
      height,
      scrollX: minX + width / 2,
      scrollY: minY + height / 2,
    }
  }
  const [x, y] = viewport.convertToViewportPoint(
    viewLeft! + target.x / viewport.userUnit,
    viewTop! - target.y / viewport.userUnit,
  )
  const left = x! / viewport.width
  const top = y! / viewport.height
  return Number.isFinite(left) && Number.isFinite(top)
    ? { target, left, top, scrollX: left, scrollY: top }
    : null
}

async function getPageSizes(pdf: PDFDocumentProxy, cancelled: () => boolean): Promise<PageSize[]> {
  const sizes: PageSize[] = Array.from({ length: pdf.numPages }, () => DEFAULT_PAGE)
  let index = 0
  // 限制并行读取的页数，避免长文档在加载时同时发起大量请求。
  const readSizes = async () => {
    while (!cancelled() && index < pdf.numPages) {
      const pageIndex = index++
      try {
        const page = await pdf.getPage(pageIndex + 1)
        const viewport = page.getViewport({ scale: 1 })
        if (Number.isFinite(viewport.width) && Number.isFinite(viewport.height) && viewport.width > 0 && viewport.height > 0) {
          sizes[pageIndex] = {
            width: viewport.width,
            height: viewport.height,
            userUnit: page.userUnit || 1,
          }
        }
      } catch {
        // 单页几何无效不影响其余页面的显示。
      }
    }
  }
  await Promise.all(Array.from({ length: Math.min(6, pdf.numPages) }, readSizes))
  return sizes
}

function captureAnchor(root: HTMLElement | null): ScrollAnchor | null {
  if (!root) return null
  const top = root.getBoundingClientRect().top + 8
  // The preview column contains only pages, ordered by increasing bottom edge.
  const pages = root.querySelector('.latex-preview-pages')?.children
  if (!pages) return null
  let start = 0
  let end = pages.length
  while (start < end) {
    const mid = Math.floor((start + end) / 2)
    if (pages[mid]!.getBoundingClientRect().bottom > top) end = mid
    else start = mid + 1
  }
  const element = pages[start]
  if (!element) return null
  const rect = element.getBoundingClientRect()
  const page = start + 1
  const availableWidth = Math.max(0, root.scrollWidth - root.clientWidth)
  return {
    page,
    fraction: clamp((top - rect.top) / Math.max(1, rect.height), 0, 1),
    horizontal: availableWidth ? root.scrollLeft / availableWidth : 0,
  }
}

function restoreAnchor(root: HTMLElement | null, anchor: ScrollAnchor | null): void {
  if (!root || !anchor) return
  const pages = root.querySelector('.latex-preview-pages')?.children
  if (!pages) return
  const element = pages[Math.min(Math.max(anchor.page - 1, 0), pages.length - 1)]
  if (!element) return
  const rect = element.getBoundingClientRect()
  const top = rect.top - root.getBoundingClientRect().top + root.scrollTop
  root.scrollTop = top + rect.height * anchor.fraction - 8
  root.scrollLeft = Math.max(0, root.scrollWidth - root.clientWidth) * anchor.horizontal
}

function PreviewPage({
  pdf,
  pageNo,
  size,
  scale,
  rotation,
  scrollRef,
  failureLabel,
  markers,
  markerKey,
  searchMatch,
  onSearchReveal,
  onSyncInverse,
}: {
  pdf: PDFDocumentProxy
  pageNo: number
  size: PageSize
  scale: number
  rotation: number
  scrollRef: RefObject<HTMLDivElement | null>
  failureLabel: string
  markers: SyncMarker[]
  markerKey: number
  searchMatch?: TextMatch
  onSearchReveal: (match: TextMatch, element: HTMLElement) => void
  onSyncInverse?: (page: number, x: number, y: number) => void
}) {
  const pageRef = useRef<HTMLDivElement>(null)
  const contentRef = useRef<HTMLDivElement>(null)
  const renderedViewport = useRef<{ scale: number; rotation: number; viewport: PageViewport } | null>(null)
  const [textDivs, setTextDivs] = useState<HTMLElement[] | null>(null)
  const [visible, setVisible] = useState(false)
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    const page = pageRef.current
    const root = scrollRef.current
    if (!page || !root) return
    if (typeof IntersectionObserver === 'undefined') {
      setVisible(true)
      return
    }
    const observer = new IntersectionObserver(
      (entries) => setVisible(entries.some((entry) => entry.isIntersecting)),
      { root, rootMargin: '600px 0px' },
    )
    observer.observe(page)
    return () => observer.disconnect()
  }, [pdf, pageNo, scrollRef])

  useEffect(() => {
    const holder = contentRef.current
    if (!holder) return
    renderedViewport.current = null
    setTextDivs(null)
    if (!visible) {
      holder.replaceChildren()
      return
    }
    let cancelled = false
    let renderTask: RenderTask | undefined
    let textLayer: TextLayer | undefined
    setFailed(false)
    void (async () => {
      try {
        const page = await pdf.getPage(pageNo)
        if (cancelled) return
        const viewport = rotatedViewport(page, scale, rotation)
        const pixelRatio = Math.min(
          window.devicePixelRatio || 1,
          2,
          Math.sqrt(MAX_RENDER_PIXELS / (viewport.width * viewport.height)),
        )
        const canvas = window.document.createElement('canvas')
        canvas.width = Math.max(1, Math.floor(viewport.width * pixelRatio))
        canvas.height = Math.max(1, Math.floor(viewport.height * pixelRatio))
        canvas.style.width = `${viewport.width}px`
        canvas.style.height = `${viewport.height}px`
        renderTask = page.render({
          canvas,
          viewport,
          transform: pixelRatio === 1 ? undefined : [pixelRatio, 0, 0, pixelRatio, 0, 0],
        })
        await renderTask.promise
        if (cancelled) return
        const text = window.document.createElement('div')
        text.className = 'latex-preview-text-layer'
        holder.replaceChildren(canvas, text)
        renderedViewport.current = { scale, rotation, viewport }
        textLayer = new TextLayer({
          textContentSource: page.streamTextContent(),
          container: text,
          viewport,
        })
        // 文本层异常时保留已绘制的页面，同时跳过选取和搜索高亮。
        await textLayer.render().then(() => {
          if (!cancelled) setTextDivs(textLayer?.textDivs ?? null)
        }).catch(() => {})
      } catch {
        if (!cancelled) setFailed(true)
      }
    })()
    return () => {
      cancelled = true
      renderTask?.cancel()
      textLayer?.cancel()
    }
  }, [pdf, pageNo, scale, rotation, visible])

  useEffect(() => {
    if (!searchMatch || !textDivs) return
    const marked = textDivs.slice(searchMatch.first, searchMatch.last + 1)
    for (const element of marked) if (element.isConnected) element.classList.add('latex-preview-search-hit')
    const first = marked.find(element => element.isConnected)
    if (first) onSearchReveal(searchMatch, first)
    return () => { for (const element of marked) element.classList.remove('latex-preview-search-hit') }
  }, [searchMatch, textDivs, onSearchReveal])

  const onPageClick = (event: MouseEvent<HTMLDivElement>) => {
    const modified = syncUsesMeta ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey
    const double = event.type === 'dblclick' && !event.metaKey && !event.ctrlKey
    if (
      !onSyncInverse || event.defaultPrevented || event.button !== 0 || event.altKey || event.shiftKey ||
      !(double || (event.type === 'click' && modified && event.detail <= 1)) ||
      (event.target instanceof Element && event.target.closest('a[href]'))
    ) return
    const selection = window.getSelection()
    if (selection && !selection.isCollapsed && selection.anchorNode && event.currentTarget.contains(selection.anchorNode)) {
      // 普通双击会选中一个单词；仅保留真正拖选的多词或跨节点选区。
      if (!double || selection.anchorNode !== selection.focusNode || /\s/.test(selection.toString().trim())) return
    }
    const rendered = renderedViewport.current
    const rect = event.currentTarget.getBoundingClientRect()
    if (!rendered || rendered.scale !== scale || rendered.rotation !== rotation || !rect.width || !rect.height) return
    const { viewport } = rendered
    const [pdfX, pdfY] = viewport.convertToPdfPoint(
      (event.clientX - rect.left) * viewport.width / rect.width,
      (event.clientY - rect.top) * viewport.height / rect.height,
    )
    const [left, , , top] = viewport.viewBox
    const x = (pdfX! - left!) * viewport.userUnit
    const y = (top! - pdfY!) * viewport.userUnit
    if (!Number.isFinite(x) || !Number.isFinite(y)) return
    event.preventDefault()
    onSyncInverse(pageNo, x, y)
  }

  const style = {
    width: size.width * scale,
    height: size.height * scale,
    '--total-scale-factor': scale * size.userUnit,
  } as CSSProperties
  return (
    <div
      ref={pageRef}
      className="latex-preview-page"
      data-latex-preview-page={pageNo}
      style={style}
      aria-label={`${pageNo}`}
      onClick={onSyncInverse ? onPageClick : undefined}
      onDoubleClick={onSyncInverse ? onPageClick : undefined}
    >
      <div ref={contentRef} className="latex-preview-page-content" />
      {markers.map((marker, i) => {
        const isBox = marker.width !== undefined && marker.height !== undefined
        return (
          <span
            key={`${markerKey}-${i}`}
            aria-hidden="true"
            className={`latex-preview-sync-marker ${isBox ? 'is-box' : 'is-point'}`}
            data-testid="latex-sync-pdf-marker"
            style={
              isBox
                ? {
                    left: `${clamp(marker.left, 0, 1) * 100}%`,
                    top: `${clamp(marker.top, 0, 1) * 100}%`,
                    width: `${clamp(marker.width!, 0, 1) * 100}%`,
                    height: `${clamp(marker.height!, 0, 1) * 100}%`,
                  }
                : {
                    left: `${clamp(marker.left, 0, 1) * 100}%`,
                    top: `${clamp(marker.top, 0, 1) * 100}%`,
                  }
            }
          />
        )
      })}
      {failed && <span className="latex-preview-page-error">{failureLabel}</span>}
    </div>
  )
}

export function LatexPreview({ document: input, compiling, lang, onExport, onDisplayed, syncTarget, syncStatus, syncReady, onSyncInverse, headerControls, layoutAction }: LatexPreviewProps) {
  const labels = labelsFor(lang)
  const [loaded, setLoaded] = useState<LoadedDocument | null>(null)
  const loadedRef = useRef<LoadedDocument | null>(null)
  const workerRef = useRef<PDFWorker | null>(null)
  const tasksRef = useRef(new Map<PDFDocumentLoadingTask, Promise<void> | null>())
  const [measured, setMeasured] = useState<{ task: PDFDocumentLoadingTask; sizes: PageSize[] } | null>(null)
  const onDisplayedRef = useRef(onDisplayed)
  onDisplayedRef.current = onDisplayed
  const retired = useRef<PDFDocumentLoadingTask[]>([])
  const scrollRef = useRef<HTMLDivElement>(null)
  const pendingAnchor = useRef<ScrollAnchor | null>(null)
  const [opening, setOpening] = useState(false)
  const [failed, setFailed] = useState(false)
  const [container, setContainer] = useState({ width: 0, height: 0 })
  const [zoom, setZoom] = useState<Zoom>('fit')
  const [rotation, setRotation] = useState(0)
  const rotationRef = useRef(rotation)
  rotationRef.current = rotation
  const [page, setPage] = useState(1)
  const [pageInput, setPageInput] = useState('1')
  // 每次同步触发递增序号，确保同一位置连续定位也能重新挂载播放动画
  const markerSeq = useRef(0)
  const [markerSource, setMarkerSource] = useState<MarkerSource | null>(null)
  const markers = useMemo(() => {
    if (!markerSource || !syncTarget || markerSource.target !== syncTarget) return []
    const viewport = rotatedViewport(markerSource.pdfPage, 1, rotation)
    return [syncTarget, ...(syncTarget.companions ?? [])]
      .filter(p => p.page === syncTarget.page && p.buildId === syncTarget.buildId)
      .map(p => syncMarkerFor(viewport, p)).filter((p): p is SyncMarker => !!p)
  }, [markerSource, syncTarget, rotation])
  const [searchOpen, setSearchOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [searchResult, setSearchResult] = useState<SearchResult | null>(null)
  const [resultIndex, setResultIndex] = useState(0)
  const searchButtonRef = useRef<HTMLButtonElement>(null)
  const searchInputRef = useRef<HTMLInputElement>(null)
  const pendingSearchReveal = useRef<TextMatch | null>(null)
  const normalizedQuery = normalizeSearch(query).trim()
  const matches = searchOpen && normalizedQuery && searchResult?.build === loaded && searchResult.query === normalizedQuery
    ? searchResult.matches : undefined
  const searchMatch = matches?.[resultIndex]
  const editingPage = useRef(false)
  const scrollFrame = useRef<number | null>(null)
  const syncScrollPosition = useRef<{ top: number; left: number } | null>(null)

  const disposeTask = useCallback((task: PDFDocumentLoadingTask): Promise<void> => {
    const tasks = tasksRef.current
    const pending = tasks.get(task)
    if (pending) return pending
    if (!tasks.has(task)) return Promise.resolve()
    const disposal = task.destroy().catch(() => {}).finally(() => { tasks.delete(task) })
    tasks.set(task, disposal)
    return disposal
  }, [])

  useEffect(() => {
    if (!input) {
      if (loadedRef.current) retired.current.push(loadedRef.current.task)
      loadedRef.current = null
      setLoaded(null)
      setMeasured(null)
      setOpening(false)
      setFailed(false)
      setPage(1)
      setPageInput('1')
      setZoom('fit')
      setRotation(0)
      setSearchOpen(false)
      setQuery('')
      setMarkerSource(null)
      syncScrollPosition.current = null
      return
    }
    let cancelled = false
    setOpening(true)
    setFailed(false)
    const assets = new URL('pdfjs/', window.document.baseURI).href
    // PDF.js 可能将输入转移给 worker，使用副本以保留调用方的字节。
    const bytes = input.bytes instanceof Uint8Array
      ? new Uint8Array(input.bytes)
      : new Uint8Array(input.bytes.slice(0))
    let task: PDFDocumentLoadingTask
    try {
      // 复用工作线程可避免每次编译完成后重新加载和初始化 PDF.js。
      let worker = workerRef.current
      if (!worker) {
        worker = new PDFWorker()
        workerRef.current = worker
        const startedWorker = worker
        void worker.promise.catch(() => {
          if (workerRef.current !== startedWorker) return
          workerRef.current = null
          const pending = [...tasksRef.current.keys()].map(disposeTask)
          void Promise.all(pending).then(() => startedWorker.destroy())
        })
      }
      task = getDocument({
        data: bytes,
        worker,
        cMapUrl: `${assets}cmaps/`,
        cMapPacked: true,
        standardFontDataUrl: `${assets}standard_fonts/`,
        wasmUrl: `${assets}wasm/`,
        enableXfa: false,
      })
      tasksRef.current.set(task, null)
    } catch {
      setOpening(false)
      setFailed(true)
      return
    }
    void (async () => {
      try {
        const pdf = await task.promise
        if (!pdf.numPages) throw new Error('The PDF contains no pages')
        const firstPage = clamp(captureAnchor(scrollRef.current)?.page ?? 1, 1, pdf.numPages)
        const first = await pdf.getPage(firstPage)
        const viewport = first.getViewport({ scale: 1 })
        const size = Number.isFinite(viewport.width) && Number.isFinite(viewport.height) && viewport.width > 0 && viewport.height > 0
          ? { width: viewport.width, height: viewport.height, userUnit: first.userUnit || 1 }
          : DEFAULT_PAGE
        const sizes = Array.from({ length: pdf.numPages }, () => size)
        if (cancelled) return
        pendingAnchor.current = captureAnchor(scrollRef.current)
        const next: LoadedDocument = { buildId: input.buildId, task, pdf, sizes }
        if (loadedRef.current) retired.current.push(loadedRef.current.task)
        loadedRef.current = next
        setLoaded(next)
        setMeasured(null)
        setOpening(false)
        if (pdf.numPages > 1) {
          // 先交付当前页；后台补齐尺寸后保持阅读锚点不变。
          void getPageSizes(pdf, () => cancelled).then((geometry) => {
            if (cancelled || loadedRef.current?.task !== task) return
            pendingAnchor.current = captureAnchor(scrollRef.current)
            setMeasured({ task, sizes: geometry })
          }).catch(() => {})
        }
      } catch {
        if (!cancelled) {
          setOpening(false)
          setFailed(true)
          void disposeTask(task)
        }
      }
    })()
    return () => {
      cancelled = true
      if (loadedRef.current?.task !== task) void disposeTask(task)
    }
    // 同一构建 ID 标识不变的 PDF 内容，即使接收到不同的对象也不重新载入。
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [input?.buildId])

  useEffect(() => () => {
    if (scrollFrame.current !== null) cancelAnimationFrame(scrollFrame.current)
    const worker = workerRef.current
    workerRef.current = null
    const pending = [...tasksRef.current.keys()].map(disposeTask)
    // 所有文档先完成释放，再销毁它们共用的工作线程。
    void Promise.all(pending).then(() => worker?.destroy())
    retired.current = []
  }, [disposeTask])

  useEffect(() => {
    const root = scrollRef.current
    if (!root) return
    const measure = () => {
      const width = root.clientWidth
      const height = root.clientHeight
      setContainer((current) => {
        if (current.width === width && current.height === height) return current
        pendingAnchor.current = captureAnchor(root)
        return { width, height }
      })
    }
    measure()
    if (typeof ResizeObserver === 'undefined') {
      window.addEventListener('resize', measure)
      return () => window.removeEventListener('resize', measure)
    }
    const observer = new ResizeObserver(measure)
    observer.observe(root)
    return () => observer.disconnect()
  }, [loaded !== null])

  const pageSizes = loaded && measured?.task === loaded.task ? measured.sizes : loaded?.sizes
  const sizes = useMemo(() => (pageSizes ?? []).map(size => rotation % 2 === 0 ? size : {
    width: size.height, height: size.width, userUnit: size.userUnit,
  }), [pageSizes, rotation])
  const { width: widestPage, height: tallestPage } = useMemo(() => sizes.reduce((largest, size) => ({
    width: Math.max(largest.width, size.width), height: Math.max(largest.height, size.height),
  }), { width: 1, height: 1 }), [sizes])
  const widthScale = container.width > 0 ? Math.max(1, container.width - PAGE_PADDING) / widestPage : 1
  const heightScale = container.height > 0 ? Math.max(1, container.height - PAGE_PADDING) / tallestPage : 1
  const scale = typeof zoom === 'number' ? zoom : zoom === 'page'
    ? Math.min(widthScale, heightScale, MAX_SCALE)
    : clamp(widthScale, MIN_SCALE, MAX_SCALE)
  const zoomChoice = typeof zoom !== 'number' || ZOOM_PRESETS.includes(zoom) ? String(zoom) : 'custom'

  useLayoutEffect(() => {
    const root = scrollRef.current
    const positioned = syncScrollPosition.current
    const preservePositionedPage = !!root && !!positioned &&
      Math.abs(root.scrollTop - positioned.top) < 1 && Math.abs(root.scrollLeft - positioned.left) < 1
    restoreAnchor(root, pendingAnchor.current)
    if (preservePositionedPage && root) syncScrollPosition.current = { top: root.scrollTop, left: root.scrollLeft }
    else syncScrollPosition.current = null
    pendingAnchor.current = null
    for (const task of retired.current.splice(0)) void disposeTask(task)
    if (loaded) {
      const anchor = captureAnchor(root)
      const next = clamp(preservePositionedPage ? page : (anchor?.page ?? page), 1, loaded.pdf.numPages)
      setPage(next)
      if (!editingPage.current) setPageInput(String(next))
    }
  }, [loaded, pageSizes, rotation, scale])

  useLayoutEffect(() => {
    onDisplayedRef.current?.(loaded?.buildId ?? null)
  }, [loaded])

  useEffect(() => {
    if (!loaded || !syncTarget || loaded.buildId !== syncTarget.buildId ||
        syncTarget.page < 1 || syncTarget.page > loaded.pdf.numPages) return
    let cancelled = false
    let timer: ReturnType<typeof setTimeout> | undefined
    void (async () => {
      const pdfPage = await loaded.pdf.getPage(syncTarget.page)
      if (cancelled) return
      const next = syncMarkerFor(rotatedViewport(pdfPage, 1, rotationRef.current), syncTarget)
      const root = scrollRef.current
      const target = root?.querySelector<HTMLElement>(`[data-latex-preview-page="${syncTarget.page}"]`)
      if (!next || !root || !target) return
      const pageRect = target.getBoundingClientRect()
      const rootRect = root.getBoundingClientRect()
      const top = root.scrollTop + pageRect.top - rootRect.top + pageRect.height * clamp(next.scrollY, 0, 1) - rootRect.height / 2
      const relativeX = pageRect.left - rootRect.left + pageRect.width * clamp(next.scrollX, 0, 1)
      const left = relativeX < 12 || relativeX > rootRect.width - 12 ? root.scrollLeft + relativeX - rootRect.width / 2 : root.scrollLeft
      const smooth = Math.abs(top - root.scrollTop) <= rootRect.height * 2 &&
        typeof window.matchMedia === 'function' && !window.matchMedia('(prefers-reduced-motion: reduce)').matches
      if (smooth && typeof root.scrollTo === 'function') {
        syncScrollPosition.current = { top: clamp(top, 0, root.scrollHeight - root.clientHeight), left: clamp(left, 0, root.scrollWidth - root.clientWidth) }
        root.scrollTo({ top, left, behavior: 'smooth' })
      } else {
        root.scrollTop = top
        root.scrollLeft = left
        syncScrollPosition.current = { top: root.scrollTop, left: root.scrollLeft }
      }
      setPage(syncTarget.page)
      if (!editingPage.current) setPageInput(String(syncTarget.page))
      setMarkerSource({ id: ++markerSeq.current, target: syncTarget, pdfPage })
      timer = setTimeout(() => setMarkerSource(null), SYNC_MARKER_MS)
    })().catch(() => {})
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [loaded, syncTarget])

  const changeZoom = (next: Zoom) => {
    if (next === zoom) return
    syncScrollPosition.current = null
    pendingAnchor.current = captureAnchor(scrollRef.current)
    setZoom(next)
  }
  const rotate = () => {
    syncScrollPosition.current = null
    pendingAnchor.current = captureAnchor(scrollRef.current)
    setRotation(value => (value + 1) % 4)
  }
  const jumpTo = useCallback((requested: number) => {
    if (!loaded) return
    syncScrollPosition.current = null
    const next = clamp(Math.trunc(requested) || 1, 1, loaded.pdf.numPages)
    const root = scrollRef.current
    const target = root?.querySelector<HTMLElement>(`[data-latex-preview-page="${next}"]`)
    if (root && target) {
      root.scrollTop = target.getBoundingClientRect().top - root.getBoundingClientRect().top + root.scrollTop - 8
    }
    setPage(next)
    setPageInput(String(next))
    if (root) syncScrollPosition.current = { top: root.scrollTop, left: root.scrollLeft }
  }, [loaded])

  useEffect(() => {
    if (!searchOpen) return
    searchInputRef.current?.focus()
  }, [searchOpen])

  useEffect(() => {
    if (!loaded || !searchOpen || !normalizedQuery) return
    let cancelled = false
    const timer = setTimeout(() => {
      void (async () => {
        const found: TextMatch[] = []
        let partial = false
        for (let pageNo = 1; !cancelled && pageNo <= loaded.pdf.numPages; pageNo++) {
          try {
            const pdfPage = await loaded.pdf.getPage(pageNo)
            if (cancelled) return
            const content = await pdfPage.getTextContent()
            if (cancelled) return
            for (const match of pageMatches(content.items.filter(item => 'str' in item), pageNo, normalizedQuery)) found.push(match)
          } catch {
            partial = true
          }
        }
        if (!cancelled) {
          setResultIndex(0)
          setSearchResult({ build: loaded, query: normalizedQuery, matches: found, partial })
        }
      })()
    }, 160)
    return () => { cancelled = true; clearTimeout(timer) }
  }, [loaded, normalizedQuery, searchOpen])

  useLayoutEffect(() => {
    pendingSearchReveal.current = searchMatch ?? null
    if (searchMatch) jumpTo(searchMatch.page)
  }, [jumpTo, searchMatch])

  const revealMatch = useCallback((match: TextMatch, element: HTMLElement) => {
    const root = scrollRef.current
    if (pendingSearchReveal.current !== match || !root) return
    pendingSearchReveal.current = null
    const hit = element.getBoundingClientRect()
    const viewport = root.getBoundingClientRect()
    if (hit.bottom > viewport.bottom - 12 || hit.top < viewport.top + 12) {
      root.scrollTop += hit.top + hit.height / 2 - viewport.top - viewport.height / 2
    }
    if (hit.right > viewport.right - 12 || hit.left < viewport.left + 12) {
      root.scrollLeft += hit.left + hit.width / 2 - viewport.left - viewport.width / 2
    }
    syncScrollPosition.current = { top: root.scrollTop, left: root.scrollLeft }
  }, [])
  const moveMatch = (direction: number) => {
    if (matches?.length) setResultIndex(index => (index + direction + matches.length) % matches.length)
  }
  const closeSearch = () => {
    setSearchOpen(false)
    setQuery('')
    setSearchResult(null)
    setResultIndex(0)
    searchButtonRef.current?.focus()
  }
  const onScroll = () => {
    if (scrollFrame.current !== null) return
    scrollFrame.current = requestAnimationFrame(() => {
      scrollFrame.current = null
      const root = scrollRef.current
      const positioned = syncScrollPosition.current
      // A SyncTeX target can be visible while the preceding page is still at the viewport top.
      if (positioned && root && root.scrollTop === positioned.top && root.scrollLeft === positioned.left)
        return
      syncScrollPosition.current = null
      const next = captureAnchor(root)?.page
      if (next) {
        setPage(next)
        if (!editingPage.current) setPageInput(String(next))
      }
    })
  }

  const previewPages = useMemo(() => loaded && sizes.map((size, index) => (
    <PreviewPage key={`${loaded.buildId}-${index}`} pdf={loaded.pdf} pageNo={index + 1}
      size={size} scale={scale} rotation={rotation} scrollRef={scrollRef} failureLabel={labels.pageFailed}
      markers={markers.filter(m => m.target.buildId === loaded.buildId && m.target.page === index + 1)}
      markerKey={markerSource?.id ?? 0}
      searchMatch={searchMatch?.page === index + 1 ? searchMatch : undefined}
      onSearchReveal={revealMatch}
      onSyncInverse={onSyncInverse && ((page, x, y) => onSyncInverse({ buildId: loaded.buildId, page, x, y }))} />
  )), [loaded, sizes, scale, rotation, labels.pageFailed, markers, markerSource, searchMatch, revealMatch, onSyncInverse])

  return (
    <section className="latex-preview" aria-label={labels.title}>
      <div className="latex-preview-toolbar">
        {loaded && (
          <span key={loaded.buildId} className="latex-preview-build-complete" aria-hidden="true" />
        )}
        <div className="latex-preview-heading">
          {headerControls}<strong>{labels.title}</strong>{layoutAction}
          {(syncStatus || (loaded && onSyncInverse)) && <span className={`latex-preview-sync-hint${syncReady ? ' is-ready' : ''}`}
            title={syncStatus ?? labels.syncHint} data-testid="latex-pdf-sync-status">{syncStatus ?? labels.syncHint}</span>}
        </div>
        <div className="latex-preview-tools">
          <button type="button" title={labels.previousPage} aria-label={labels.previousPage}
            disabled={!loaded || page <= 1} onClick={() => jumpTo(page - 1)}><V2Icon name="chevron-left" size={16} /></button>
          <input type="number" min={1} max={loaded?.pdf.numPages ?? 1} aria-label={labels.pageNumber}
            disabled={!loaded} value={pageInput} onFocus={() => { editingPage.current = true }}
            onChange={(event) => setPageInput(event.target.value)}
            onBlur={() => { editingPage.current = false; jumpTo(Number(pageInput)) }}
            onKeyDown={(event) => { if (event.key === 'Enter') event.currentTarget.blur() }} />
          <span className="latex-preview-count">/ {loaded?.pdf.numPages ?? 0}</span>
          <button type="button" title={labels.nextPage} aria-label={labels.nextPage}
            disabled={!loaded || page >= loaded.pdf.numPages} onClick={() => jumpTo(page + 1)}><V2Icon name="chevron-right" size={16} /></button>
          <span className="latex-preview-separator" />
          <button type="button" title={labels.zoomOut} aria-label={labels.zoomOut}
            disabled={!loaded || scale <= MIN_SCALE} onClick={() => changeZoom(clamp(scale / 1.2, MIN_SCALE, MAX_SCALE))}><V2Icon name="zoom-out" size={16} /></button>
          <Dropdown className="latex-preview-zoom-select" ariaLabel={labels.zoom} disabled={!loaded} value={zoomChoice}
             onPick={value => {
               if (value === 'fit' || value === 'page') changeZoom(value)
               else if (value !== 'custom') changeZoom(Number(value))
             }}
             options={[
               { value: 'fit', label: labels.fitWidth },
               { value: 'page', label: labels.fitPage },
               ...(zoomChoice === 'custom' ? [{ value: 'custom', label: `${Math.round(scale * 100)}%` }] : []),
               ...ZOOM_PRESETS.map(value => ({ value: String(value), label: `${Math.round(value * 100)}%` })),
             ]} />
           <output className="latex-preview-zoom" aria-label={labels.zoom}>{Math.round(scale * 100)}%</output>
          <button type="button" title={labels.zoomIn} aria-label={labels.zoomIn}
            disabled={!loaded || scale >= MAX_SCALE} onClick={() => changeZoom(clamp(scale * 1.2, MIN_SCALE, MAX_SCALE))}><V2Icon name="zoom-in" size={16} /></button>
          <button type="button" title={labels.fitWidth} aria-label={labels.fitWidth} aria-pressed={zoom === 'fit'}
            disabled={!loaded} onClick={() => changeZoom('fit')}><V2Icon name="fit-width" size={15} /></button>
          <button type="button" title={labels.fitPage} aria-label={labels.fitPage} aria-pressed={zoom === 'page'}
             disabled={!loaded} onClick={() => changeZoom('page')}><V2Icon name="fit-page" size={15} /></button>
           <button type="button" title={labels.rotate} aria-label={labels.rotate}
             disabled={!loaded} onClick={rotate}><V2Icon name="rotate-right" size={16} /></button>
           <button type="button" ref={searchButtonRef} title={labels.search} aria-label={labels.search} aria-expanded={searchOpen}
             disabled={!loaded} onClick={() => searchOpen ? closeSearch() : setSearchOpen(true)}><V2Icon name="search" size={16} /></button>
           {onExport && <button type="button" title={labels.export} aria-label={labels.export}
            disabled={!loaded} onClick={() => { if (loaded) onExport(loaded.buildId) }}><V2Icon name="download" size={16} /></button>}
        </div>
      </div>
      {loaded && searchOpen && <form className="latex-preview-search latex-preview-tools" role="search" aria-label={labels.search}
        onSubmit={event => { event.preventDefault(); moveMatch(1) }}
        onKeyDown={event => {
          if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); closeSearch() }
          if (event.key === 'Enter' && event.shiftKey && event.target === searchInputRef.current) {
            event.preventDefault(); moveMatch(-1)
          }
        }}>
        <input ref={searchInputRef} className="latex-preview-search-input" type="search" aria-label={labels.search}
          placeholder={labels.search} value={query} onChange={event => setQuery(event.target.value)} />
        <span className="latex-preview-search-status" role="status">
          {normalizedQuery && (!matches ? labels.searching : matches.length ? labels.match(resultIndex + 1, matches.length) : labels.missing)}
          {matches && searchResult?.partial && ` · ${labels.partial}`}
        </span>
        <button type="button" title={labels.previousMatch} aria-label={labels.previousMatch} disabled={!matches?.length}
          onClick={() => moveMatch(-1)}><V2Icon name="chevron-up" size={16} /></button>
        <button type="submit" title={labels.nextMatch} aria-label={labels.nextMatch} disabled={!matches?.length}><V2Icon name="chevron-down" size={16} /></button>
        <button type="button" title={labels.closeSearch} aria-label={labels.closeSearch} onClick={closeSearch}><V2Icon name="close" size={16} /></button>
      </form>}
      {(compiling || opening || failed) && (
        <div className={`latex-preview-status${failed ? ' is-error' : ''}`} role="status">
          {failed ? `${labels.failed}${loaded ? ` ${labels.previous}` : ''}` : compiling ? (loaded ? labels.compilingPrevious : labels.compiling) : labels.opening}
        </div>
      )}
      <div ref={scrollRef} className="latex-preview-scroll" onScroll={onScroll}>
        {loaded ? (
          <div className="latex-preview-pages">
            {previewPages}
          </div>
        ) : (
          <div className="latex-preview-empty"><V2Icon name="file-pdf" size={26} /><span>{labels.empty}</span></div>
        )}
      </div>
    </section>
  )
}
