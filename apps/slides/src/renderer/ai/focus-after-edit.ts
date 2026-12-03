export async function captureAfterTextCommit(options: {
  blurEditor(): void
  editing(): boolean
  flushNotes(): Promise<void>
  capture(): void | Promise<void>
}): Promise<void> {
  options.blurEditor()
  for (let i = 0; i < 80 && options.editing(); i++)
    await new Promise((resolve) => setTimeout(resolve, 25))
  if (options.editing()) throw new Error('幻灯片文字尚未完成提交，请稍后重试')
  await options.flushNotes()
  await options.capture()
}
