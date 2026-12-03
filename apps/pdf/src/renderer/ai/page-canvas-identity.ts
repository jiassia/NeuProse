interface PageCanvasIdentity {
  document: object
  pageNo: number
  scale: number
  rotationDelta: number
}

const identities = new WeakMap<HTMLCanvasElement, PageCanvasIdentity>()

export function rememberPageCanvas(canvas: HTMLCanvasElement, identity: PageCanvasIdentity): void {
  identities.set(canvas, identity)
}

export function isCurrentPageCanvas(canvas: HTMLCanvasElement, expected: PageCanvasIdentity): boolean {
  const actual = identities.get(canvas)
  return !!actual && actual.document === expected.document && actual.pageNo === expected.pageNo &&
    actual.scale === expected.scale && actual.rotationDelta === expected.rotationDelta
}
