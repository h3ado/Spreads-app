/**
 * The branch the open workbook is on, for the file bar's chip (src/app/App.tsx), without the
 * shell importing the branches feature. Set by src/branches/index.ts.
 */

export interface BranchChip {
  /** The branch's name; null on the main line. */
  name: string | null
}

let chip: BranchChip = { name: null }
let opener: (() => void) | null = null
const listeners = new Set<() => void>()

export function getBranchChip(): BranchChip {
  return chip
}

export function subscribeBranchChip(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function setBranchChip(name: string | null): void {
  if (chip.name === name) return
  chip = { name }
  for (const listener of [...listeners]) listener()
}

/** What clicking the chip does (opens the Branches dialog). */
export function setBranchChipAction(next: (() => void) | null): void {
  opener = next
}

export function openBranchesFromChip(): void {
  opener?.()
}
