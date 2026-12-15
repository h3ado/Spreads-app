/**
 * The concept table of the EDGAR import (shared with the server, which keeps only these concepts
 * of a company's facts): standard lines with US GAAP and IFRS concepts in priority order.
 */
import { LINE_CONCEPTS } from '../../../server/edgar/concepts.mjs'
import type { LineConcepts } from './types'

export { LINE_CONCEPTS }

export const LINES: Record<string, LineConcepts> = Object.fromEntries(LINE_CONCEPTS.map((line) => [line.key, line]))

export type Taxonomy = 'us-gaap' | 'ifrs-full'

/** The concepts of a line for a taxonomy, as `taxonomy:Concept`, best first. */
export function conceptsOf(line: LineConcepts, taxonomy: Taxonomy): string[] {
  return [
    ...(taxonomy === 'us-gaap' ? line.usGaap.map((c) => `us-gaap:${c}`) : line.ifrs.map((c) => `ifrs-full:${c}`)),
    ...(line.dei ?? []).map((c) => `dei:${c}`),
  ]
}
