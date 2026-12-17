/**
 * Names of the app's own finance functions (src/functions/finance/index.ts registers them).
 * Kept free of imports so the .xlsx exporter can recognise them without loading the engine;
 * a test checks the two lists agree.
 */
export const FINANCE_FUNCTION_NAMES = [
  'DAYCOUNT', 'YEARFRAC.CONV', 'BS.PRICE', 'BS.DELTA', 'BS.GAMMA', 'BS.VEGA', 'BS.THETA', 'BS.RHO', 'BS.IMPLIEDVOL',
  'BOND.CONVEXITY', 'CAGR', 'CAGR.RANGE', 'XIRR.ROBUST', 'PAYBACK', 'DISCOUNTED.PAYBACK', 'WACC', 'CAPM',
  'TA.RETURNS', 'TA.SMA', 'TA.EMA', 'TA.RSI', 'TA.MACD', 'TA.BOLLINGER', 'TA.ATR',
  'PERF.VOL', 'PERF.SHARPE', 'PERF.SORTINO', 'PERF.MAXDRAWDOWN', 'PERF.DRAWDOWN', 'PERF.BETA', 'PERF.VAR', 'PERF.CVAR',
] as const

/** Live scenario functions (src/finance/scenarios/functions.ts): app functions too, exported as values. */
export const SCENARIO_FUNCTION_NAMES = ['SCENARIO', 'SCENARIO.VALUE'] as const

const escaped = [...FINANCE_FUNCTION_NAMES, ...SCENARIO_FUNCTION_NAMES].map((name) => name.replaceAll('.', '\\.')).join('|')
/** Matches a call of one of them (or of the scenario functions) in formula text (not a longer name ending the same way). Quoted text is not skipped here. */
export const FINANCE_CALL = new RegExp(`(^|[^A-Za-z0-9_.])(${escaped})\\s*\\(`, 'i')
