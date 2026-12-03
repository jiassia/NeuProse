export interface ToastData {
  text: string
  kind: 'success' | 'error'
}

let emit: ((toast: ToastData) => void) | null = null

export function setToastEmitter(fn: ((toast: ToastData) => void) | null): void {
  emit = fn
}

export function showToast(text: string, kind: 'success' | 'error' = 'success'): void {
  emit?.({ text, kind })
}
