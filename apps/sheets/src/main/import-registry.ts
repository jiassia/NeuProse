export type ImportOwner = number

export class ImportRegistry {

  private readonly running = new Map<ImportOwner, AbortController>()

  start(owner: ImportOwner): AbortController {
    const controller = new AbortController()
    this.running.set(owner, controller)
    return controller
  }

  cancel(owner: ImportOwner): boolean {
    const controller = this.running.get(owner)
    if (!controller) return false
    controller.abort()
    return true
  }

  controllerFor(owner: ImportOwner): AbortController | undefined {
    return this.running.get(owner)
  }

  wasCancelled(controller: AbortController): boolean {
    return controller.signal.aborted
  }

  finish(owner: ImportOwner, controller: AbortController): boolean {
    if (this.running.get(owner) !== controller) return false
    this.running.delete(owner)
    return true
  }
}
