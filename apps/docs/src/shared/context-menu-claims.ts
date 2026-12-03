const MAX_AGE_MS = 2000

export class ClickClaims {
  private claims: Array<{ seq: number; at: number }> = []

  claim(seq: number, now: number): void {
    this.prune(now)
    this.claims.push({ seq, at: now })
  }

  take(now: number): number | null {
    this.prune(now)
    return this.claims.shift()?.seq ?? null
  }

  private prune(now: number): void {
    this.claims = this.claims.filter((c) => now - c.at <= MAX_AGE_MS)
  }
}
