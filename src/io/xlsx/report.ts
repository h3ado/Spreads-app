/**
 * What an import or export dropped or approximated, in words a user understands.
 *
 * Every part converter adds lines here instead of failing silently. Identical
 * lines are merged with a count, so "5 conditional formatting rules ..." is one
 * line, not five.
 */

export type ReportSeverity = 'info' | 'approximated' | 'dropped'

export interface ReportItem {
  /** Which part of the file: 'Charts', 'Conditional formatting', ... */
  part: string
  severity: ReportSeverity
  message: string
  /** How many times the same message was added. */
  count: number
}

export class FileReport {
  readonly items: ReportItem[] = []
  private readonly index = new Map<string, ReportItem>()

  add(part: string, severity: ReportSeverity, message: string, count = 1): void {
    const key = `${part}\u0000${severity}\u0000${message}`
    const existing = this.index.get(key)
    if (existing) {
      existing.count += count
      return
    }
    const item: ReportItem = { part, severity, message, count }
    this.index.set(key, item)
    this.items.push(item)
  }

  info(part: string, message: string, count = 1): void {
    this.add(part, 'info', message, count)
  }

  approximated(part: string, message: string, count = 1): void {
    this.add(part, 'approximated', message, count)
  }

  dropped(part: string, message: string, count = 1): void {
    this.add(part, 'dropped', message, count)
  }

  /** Lines that tell the user something was lost or changed (not the purely informational ones). */
  get problems(): ReportItem[] {
    return this.items.filter((item) => item.severity !== 'info')
  }

  get isEmpty(): boolean {
    return this.items.length === 0
  }
}

/** One readable line: "Charts: 3 × chart 'Revenue' ...". */
export function formatReportItem(item: ReportItem): string {
  const count = item.count > 1 ? ` (${item.count}×)` : ''
  return `${item.part}: ${item.message}${count}`
}
