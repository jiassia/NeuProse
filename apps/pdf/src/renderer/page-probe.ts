export interface PageGeometry {
  width: number
  height: number
  rotate: number
  origin: [number, number]
  userUnit: number
}

export interface PageProbeFailure {

  page: number
  message: string
}

export interface PageProbeResult {
  pages: PageGeometry[]
  failures: PageProbeFailure[]
}

const FALLBACK: PageGeometry = { width: 595, height: 842, rotate: 0, origin: [0, 0], userUnit: 1 }

export async function probePageGeometry(doc: {
  numPages: number
  getPage: (n: number) => Promise<{
    getViewport: (o: { scale: number; rotation: number }) => { width: number; height: number }
    rotate?: number | null
    view: number[]
    userUnit?: number | null
  }>
}): Promise<PageProbeResult> {
  const pages: PageGeometry[] = []
  const failures: PageProbeFailure[] = []
  let lastGood = FALLBACK
  for (let i = 1; i <= doc.numPages; i++) {
    try {
      const page = await doc.getPage(i)

      const vp = page.getViewport({ scale: 1, rotation: 0 })
      const geo: PageGeometry = {
        width: vp.width,
        height: vp.height,
        rotate: page.rotate ?? 0,
        origin: [page.view[0] ?? 0, page.view[1] ?? 0],
        userUnit: page.userUnit ?? 1,
      }
      pages.push(geo)
      lastGood = geo
    } catch (err) {
      failures.push({ page: i, message: err instanceof Error ? err.message : String(err) })
      pages.push(lastGood)
    }
  }
  return { pages, failures }
}
