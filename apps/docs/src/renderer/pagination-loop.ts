export const MAX_FOLLOW_UP_PASSES = 6

const MAX_SAME_REASON = 3

export type FollowUpVerdict = 'run' | 'repeat' | 'cap'

export class FollowUpChain {

  readonly log: string[] = []

  passes = 0

  stops = 0
  private counts = new Map<string, number>()

  private pending = new Set<string>()

  private refused = new Map<string, FollowUpVerdict>()

  reset(): void {
    this.log.length = 0
    this.passes = 0
    this.stops = 0
    this.counts.clear()
    this.pending.clear()
    this.refused.clear()
  }

  beginPass(): void {
    this.passes++
    this.pending.clear()
  }

  request(reason: string, dirtyIndex: number | null): FollowUpVerdict {
    const key = dirtyIndex === null ? reason : `${reason}@${dirtyIndex}`
    const earlier = this.refused.get(key)
    if (earlier) {
      this.log.push(`${reason}!${earlier}`)
      return earlier
    }
    this.log.push(reason)
    if (this.pending.has(key)) return 'run'
    const n = (this.counts.get(key) ?? 0) + 1
    this.counts.set(key, n)
    let verdict: FollowUpVerdict = 'run'
    if (this.passes >= MAX_FOLLOW_UP_PASSES) verdict = 'cap'
    else if (n > MAX_SAME_REASON) verdict = 'repeat'
    if (verdict === 'run') this.pending.add(key)
    else {
      this.stops++
      this.refused.set(key, verdict)
      this.log[this.log.length - 1] = `${reason}!${verdict}`
    }
    return verdict
  }
}
