import { randomUUID } from 'node:crypto'
import { ipcMain, type IpcMainEvent, type WebContents } from 'electron'
import type { RenderSlide } from '@neuprose/pptx-render'
import type {
  AnnotatedCaptureOutput,
  AnnotatedCaptureRequest,
  AnnotatedCaptureResult,
} from '../shared/ipc'

const pendingRequests = new Map<
  string,
  {
    wcId: number
    resolve(result: AnnotatedCaptureOutput): void
    reject(error: Error): void
    timer: ReturnType<typeof setTimeout>
  }
>()

let handlerRegistered = false

export function registerAnnotatedCaptureIpc(): void {
  if (handlerRegistered) return
  handlerRegistered = true
  ipcMain.on('slides:capture-annotated-reply', (event: IpcMainEvent, payload: AnnotatedCaptureResult) => {
    if (!payload || typeof payload.requestId !== 'string') return
    const pending = pendingRequests.get(payload.requestId)
    if (!pending || pending.wcId !== event.sender.id || event.senderFrame !== event.sender.mainFrame) return
    pendingRequests.delete(payload.requestId)
    clearTimeout(pending.timer)
    if (!payload.ok || !payload.output) {
      pending.reject(new Error(payload.error || '幻灯片标注截图渲染失败'))
      return
    }
    pending.resolve(payload.output)
  })
}

export function captureAnnotatedSlideViaWebContents(
  wc: WebContents,
  slide: RenderSlide,
  options: AnnotatedCaptureRequest['options'] = {},
  signal?: AbortSignal,
): Promise<AnnotatedCaptureOutput> {
  registerAnnotatedCaptureIpc()
  if (wc.isDestroyed()) {
    return Promise.reject(new Error('DOCUMENT_CLOSED: 幻灯片视图已关闭，无法生成视觉标注截图'))
  }
  if (signal?.aborted) {
    return Promise.reject(new Error('TASK_STOPPING: 任务已停止'))
  }
  const requestId = randomUUID()
  return new Promise<AnnotatedCaptureOutput>((resolve, reject) => {
    const cleanup = () => {
      signal?.removeEventListener('abort', onAbort)
      wc.removeListener('destroyed', onDestroyed)
    }
    const onAbort = () => {
      const entry = pendingRequests.get(requestId)
      if (!entry) return
      pendingRequests.delete(requestId)
      clearTimeout(entry.timer)
      cleanup()
      reject(new Error('TASK_STOPPING: 视觉标注截图已取消'))
    }
    const onDestroyed = () => {
      const entry = pendingRequests.get(requestId)
      if (!entry) return
      pendingRequests.delete(requestId)
      clearTimeout(entry.timer)
      cleanup()
      reject(new Error('DOCUMENT_CLOSED: 幻灯片窗口在截图完成前已关闭'))
    }
    const timer = setTimeout(() => {
      const entry = pendingRequests.get(requestId)
      if (!entry) return
      pendingRequests.delete(requestId)
      cleanup()
      reject(new Error('HOST_TIMEOUT: 幻灯片视觉标注截图超时'))
    }, 20_000)

    pendingRequests.set(requestId, {
      wcId: wc.id,
      resolve: (output) => {
        cleanup()
        resolve(output)
      },
      reject: (error) => {
        cleanup()
        reject(error)
      },
      timer,
    })
    signal?.addEventListener('abort', onAbort, { once: true })
    wc.once('destroyed', onDestroyed)
    const request: AnnotatedCaptureRequest = { requestId, slide, options }
    wc.send('slides:capture-annotated-request', request)
  })
}
