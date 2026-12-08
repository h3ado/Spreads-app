import type { CellValue } from '../engine'

/**
 * One parity case: a formula and the value Microsoft Excel gives for it.
 *
 * Expected values come from the examples in Microsoft's function reference and from
 * closed forms (computed independently of this app, to full double precision, and
 * checked against the rounded figure Microsoft prints). They are Excel's answers,
 * not this app's: a case is never edited to match what the engine returns. A case
 * the engine gets wrong is listed in known-differences.json and stays in the suite
 * as an expected failure.
 */
export interface ParityCase {
  formula: string
  /** A single value, or the rows a formula spills. Errors are their text, e.g. '#N/A'. */
  expected: CellValue | CellValue[][]
  /** Relative tolerance for numbers. Default 1e-9; iterative functions (IRR, XIRR, RATE, YIELD) use 1e-7. */
  tolerance?: number
}

export const DEFAULT_TOLERANCE = 1e-9
export const ITERATIVE_TOLERANCE = 1e-7

export function c(formula: string, expected: ParityCase['expected'], tolerance?: number): ParityCase {
  return { formula, expected, tolerance }
}

/** Excel serial number of a date (1900 date system). */
export function serial(year: number, month: number, day: number): number {
  return Math.round((Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86_400_000)
}

/**
 * Cells the cases refer to. Kept small and fixed so every expected value can be
 * checked by hand.
 *
 *      A        B       C      D      E            G    H        J..N            P        R         T        U       V           X       Y
 *  1   Product  Region  Units  Price  Date              (lookup) Q1 Q2 Q3 Q4 Total (sample) (errors) (flows) (flows) (dates)     Region  Product
 *  2   Apple    East    10     1.5    2024-01-15   10   ten      100 200 300 400 1000 1345  5        -70000  -10000  2008-01-01  East    Date
 *  ...
 */
export const FIXTURE: Record<string, CellValue> = {
  A1: 'Product', B1: 'Region', C1: 'Units', D1: 'Price', E1: 'Date',
  A2: 'Apple', B2: 'East', C2: 10, D2: 1.5, E2: serial(2024, 1, 15),
  A3: 'Banana', B3: 'West', C3: 20, D3: 0.5, E3: serial(2024, 2, 10),
  A4: 'Cherry', B4: 'East', C4: 15, D4: 3, E4: serial(2024, 3, 5),
  A5: 'Apple', B5: 'West', C5: 5, D5: 1.6, E5: serial(2024, 3, 20),
  A6: 'Banana', B6: 'East', C6: 30, D6: 0.55, E6: serial(2024, 4, 1),
  A7: 'Cherry', B7: 'West', C7: 25, D7: 3.2, E7: serial(2024, 4, 18),
  A8: 'Date', B8: 'North', C8: 8, D8: 7, E8: serial(2024, 5, 2),
  // Sorted keys for approximate matching.
  G2: 10, H2: 'ten', G3: 20, H3: 'twenty', G4: 30, H4: 'thirty', G5: 40, H5: 'forty', G6: 50, H6: 'fifty',
  // A horizontal table.
  J1: 'Q1', K1: 'Q2', L1: 'Q3', M1: 'Q4', N1: 'Total',
  J2: 100, K2: 200, L2: 300, M2: 400, N2: 1000,
  // The sample Microsoft uses for STDEV and VAR (breaking strength of ten tools).
  P2: 1345, P3: 1301, P4: 1368, P5: 1322, P6: 1310, P7: 1370, P8: 1318, P9: 1350, P10: 1303, P11: 1299,
  // Numbers with an error among them.
  R2: 5, R3: 15, R4: '=1/0', R5: 25, R6: 35,
  // Cash flows from Microsoft's IRR and XIRR examples.
  T2: -70000, T3: 12000, T4: 15000, T5: 18000, T6: 21000, T7: 26000,
  U2: -10000, U3: 2750, U4: 4250, U5: 3250, U6: 2750,
  V2: serial(2008, 1, 1), V3: serial(2008, 3, 1), V4: serial(2008, 10, 30), V5: serial(2009, 2, 15), V6: serial(2009, 4, 1),
  // Criteria ranges for the database functions.
  X1: 'Region', X2: 'East', Y1: 'Product', Y2: 'Date',
  // Text and mixed content.
  AB2: 'apple', AB3: '', AB4: 'Cherry', AC2: 10, AC3: 'text', AC4: true,
  // A formula that spills over AE2:AE4, for the spill-range operator.
  AE2: '=SEQUENCE(3)',
}
