export interface MeasureScale {

  unitsPerPt: number
  unit: string
}

export function formatLength(pts: number, scale: MeasureScale): string {
  const value = pts / scale.unitsPerPt
  return `${value.toFixed(2)} ${scale.unit}`
}

export function parseCalibration(
  value: string,
  unit: string,
  drawnPts: number,
): MeasureScale | null {
  const parsed = Number(value)
  if (!Number.isFinite(parsed) || parsed <= 0 || unit.trim() === '' || unit.length > 12) return null
  if (!Number.isFinite(drawnPts) || drawnPts <= 0) return null
  return { unitsPerPt: drawnPts / parsed, unit: unit.trim() }
}
