let headless = false

export function setHeadlessMode(on: boolean): void {
  headless = on
}

export function isHeadlessMode(): boolean {
  return headless
}
