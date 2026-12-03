export interface Viewport {
  width: number
  height: number
  deviceScaleFactor: number
}

export interface ClipRect {
  x: number
  y: number
  width: number
  height: number
}

export interface ScreenshotOptions {

  clip?: ClipRect

  omitBackground?: boolean
}

export interface BrowserDriver {
  setViewport(viewport: Viewport): Promise<void>

  goto(url: string, options: { timeoutMs: number }): Promise<void>

  evaluate<T>(fn: string | ((arg?: any) => T | Promise<T>), arg?: unknown): Promise<T>

  addScript(source: string): Promise<void>

  addInitScript(source: string): Promise<void>
  screenshot(options: ScreenshotOptions): Promise<Uint8Array>

  screenshotElement(
    selector: string,
    options: Pick<ScreenshotOptions, 'omitBackground'>,
  ): Promise<Uint8Array | null>
  elementExists(selector: string): Promise<boolean>
  close(): Promise<void>
}
