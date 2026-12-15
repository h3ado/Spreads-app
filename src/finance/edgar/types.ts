/**
 * What the app's server sends for SEC EDGAR (server/edgar/): companies from the ticker file and a
 * company's XBRL facts, already checked and reduced to the concepts the import reads. The browser
 * reads them strictly again (./client.ts) before anything here uses them.
 */
import type { LineConcepts, LineKind, StatementKey } from '../../../server/edgar/concepts.mjs'

export type { LineConcepts, LineKind, StatementKey }

export interface Company {
  /** Ten digits, zero-padded. */
  cik: string
  ticker: string
  name: string
}

/** One XBRL fact as EDGAR's companyfacts API lists it. */
export interface Fact {
  val: number
  /** `YYYY-MM-DD`; with `start` a duration, without an instant. */
  end: string
  start?: string
  /** Fiscal year and period of the filing the fact came from (not of the fact's own period). */
  fy: number | null
  fp: string | null
  form: string
  filed: string
  frame?: string
  accn: string
}

export interface ConceptFacts {
  label: string | null
  /** Facts by unit: `USD`, `USD/shares`, `shares`, `EUR`… */
  units: Record<string, Fact[]>
}

export interface CompanyFacts {
  cik: string
  ticker: string | null
  name: string
  /** By `taxonomy:Concept` (`us-gaap:Revenues`, `ifrs-full:Revenue`, `dei:EntityCommonStockSharesOutstanding`). */
  concepts: Record<string, ConceptFacts>
  /** Facts the server dropped as malformed or over its caps. */
  dropped: number
}

export type Frequency = 'annual' | 'quarterly'
