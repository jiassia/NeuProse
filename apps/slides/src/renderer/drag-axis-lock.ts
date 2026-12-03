export function constrainAxis(dx: number, dy: number): { dx: number; dy: number } {
  return Math.abs(dy) > Math.abs(dx) ? { dx: 0, dy } : { dx, dy: 0 }
}
