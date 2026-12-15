/**
 * Names of the app's own finance functions (src/functions/finance/index.ts registers them).
 * Kept free of imports so the .xlsx exporter can recognise them without loading the engine;
 * a test checks the two lists agree.
 */
export const FINANCE_FUNCTION_NAMES = [
  'DAYCOUNT', 'YEARFRAC.CONV', 'BS.PRICE', 'BS.DELTA', 'BS.GAMMA', 'BS.VEGA', 'BS.THETA', 'BS.RHO', 'BS.IMPLIEDVOL',
  'BOND.CONVEXITY', 'CAGR', 'CAGR.RANGE', 'XIRR.ROBUST', 'PAYBACK', 'DISCOUNTED.PAYBACK', 'WACC', 'CAPM',
] as const

/** Live scenario functions (src/finance/scenarios/functions.ts): app functions too, exported as values. */
export const SCENARIO_FUNCTION_NAMES = ['SCENARIO', 'SCENARIO.VALUE'] as const

const escaped = [...FINANCE_FUNCTION_NAMES, ...SCENARIO_FUNCTION_NAMES].map((name) => name.replace('.', '\\.')).join('|')
/** Matches a call of one of them (or of the scenario functions) in formula text (not a longer name ending the same way). Quoted text is not skipped here. */
export const FINANCE_CALL = new RegExp(`(^|[^A-Za-z0-9_.])(${escaped})\\s*\\(`, 'i')
