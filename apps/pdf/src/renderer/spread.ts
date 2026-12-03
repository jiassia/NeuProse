export function spreadRows(visList: number[], spread: 1 | 2): number[][] {
  if (spread === 1) return visList.map((i) => [i])
  const out: number[][] = []
  for (let i = 0; i < visList.length; i += 2) out.push(visList.slice(i, i + 2))
  return out
}

export function rowOfVisIdx(visIdx: number, spread: 1 | 2): number {
  return spread === 1 ? visIdx : Math.floor(visIdx / 2)
}

export function stepPage(visList: number[], spread: 1 | 2, page: number, dir: 1 | -1): number {
  const rows = spreadRows(visList, spread)
  if (rows.length === 0) return page
  const cur = rowOfVisIdx(page - 1, spread)
  const target = Math.min(Math.max(0, cur + dir), rows.length - 1)
  return visList.indexOf(rows[target]![0]!) + 1
}
