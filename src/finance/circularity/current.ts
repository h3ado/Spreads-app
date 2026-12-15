/**
 * The circularity chip in the file bar (src/app/App.tsx), without the shell importing the
 * feature: "Circular: converged in 14 it.", "Circular: NOT converged (Δ 0.37)",
 * "Circular references (iteration off)". Set by ./index.ts; hidden when there are no loops.
 */
import type { ChipTone } from './model'

export interface CircularityChip {
  text: string
  tone: ChipTone
  /** Some loop is diverging or ends in an error: the chip suggests breaking it. */
  suggestBreak: boolean
}

const HIDDEN: CircularityChip = { text: '', tone: 'info', suggestBreak: false }
let chip: CircularityChip = HIDDEN
let opener: (() => void) | null = null
const listeners = new Set<() => void>()

export function getCircularityChip(): CircularityChip {
  return chip
}

export function subscribeCircularityChip(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function setCircularityChip(next: CircularityChip | null): void {
  const value = next ?? HIDDEN
  if (value.text === chip.text && value.tone === chip.tone && value.suggestBreak === chip.suggestBreak) return
  chip = value
  for (const listener of [...listeners]) listener()
}

/** What clicking the chip does (opens the Circularity panel). */
export function setCircularityChipAction(next: (() => void) | null): void {
  opener = next
}

export function openCircularityFromChip(): void {
  opener?.()
}
