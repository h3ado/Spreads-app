import type { BaseFunction, IFunctionInfo, IFunctionNames } from '@univerjs/engine-formula'
import type { Ctor } from '@univerjs/presets'
import { describe, FunctionType } from '../helpers'
import { BsDelta, BsGamma, BsImpliedVol, BsPrice, BsRho, BsTheta, BsVega } from './black-scholes'
import { BondConvexity } from './convexity'
import { DayCount, YearFracConv } from './daycount'
import { TaAtr, TaBollinger, TaEma, TaMacd, TaReturns, TaRsi, TaSma } from './indicators'
import { PerfBeta, PerfCvar, PerfDrawdown, PerfMaxDrawdown, PerfSharpe, PerfSortino, PerfVar, PerfVol } from './performance'
import { Cagr, CagrRange, Capm, DiscountedPayback, Payback, Wacc, XirrRobust } from './returns'

/**
 * The app's own finance functions (not in Excel): day-count conventions, Black-Scholes,
 * bond convexity, growth rates, robust XIRR, payback, WACC, CAPM, technical indicators (TA.*)
 * and performance/risk measures (PERF.*). Each file documents
 * its conventions. Registered on both threads through src/functions/index.ts; listed under
 * "App functions" in docs/function-coverage.md. Excel has none of them, so .xlsx export
 * writes their cells as values (src/io/xlsx/whatif.ts, formulaFilter).
 */

export const financeFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = ([
  [DayCount, 'DAYCOUNT'],
  [YearFracConv, 'YEARFRAC.CONV'],
  [BsPrice, 'BS.PRICE'],
  [BsDelta, 'BS.DELTA'],
  [BsGamma, 'BS.GAMMA'],
  [BsVega, 'BS.VEGA'],
  [BsTheta, 'BS.THETA'],
  [BsRho, 'BS.RHO'],
  [BsImpliedVol, 'BS.IMPLIEDVOL'],
  [BondConvexity, 'BOND.CONVEXITY'],
  [Cagr, 'CAGR'],
  [CagrRange, 'CAGR.RANGE'],
  [XirrRobust, 'XIRR.ROBUST'],
  [Payback, 'PAYBACK'],
  [DiscountedPayback, 'DISCOUNTED.PAYBACK'],
  [Wacc, 'WACC'],
  [Capm, 'CAPM'],
  [TaReturns, 'TA.RETURNS'],
  [TaSma, 'TA.SMA'],
  [TaEma, 'TA.EMA'],
  [TaRsi, 'TA.RSI'],
  [TaMacd, 'TA.MACD'],
  [TaBollinger, 'TA.BOLLINGER'],
  [TaAtr, 'TA.ATR'],
  [PerfVol, 'PERF.VOL'],
  [PerfSharpe, 'PERF.SHARPE'],
  [PerfSortino, 'PERF.SORTINO'],
  [PerfMaxDrawdown, 'PERF.MAXDRAWDOWN'],
  [PerfDrawdown, 'PERF.DRAWDOWN'],
  [PerfBeta, 'PERF.BETA'],
  [PerfVar, 'PERF.VAR'],
  [PerfCvar, 'PERF.CVAR'],
] as Array<[unknown, string]>).map(([ctor, name]) => [ctor as Ctor<BaseFunction>, name as IFunctionNames])


const F = FunctionType.Financial
const CONVENTIONS = '"30/360 US", "30E/360", "30E/360 ISDA", "ACT/360", "ACT/365F", "ACT/ACT ISDA", "ACT/ACT ICMA" or "BUS/252"'
const OPTION_ARGS: Array<[string, string, string]> = [
  ['type', '"call" or "put".', '"call"'],
  ['spot', 'Price of the underlying now (> 0).', '100'],
  ['strike', 'Strike price (> 0).', '100'],
  ['years', 'Time to expiry in years (> 0).', '1'],
  ['vol', 'Annual volatility as a decimal (0.2 = 20%).', '0.2'],
  ['rate', 'Risk-free rate, continuously compounded.', '0.05'],
]
const DIVIDEND: [string, string, string, 'optional'] = ['dividend_yield', 'Continuous dividend yield (default 0).', '0', 'optional']
const TA_NOTE = 'Prices oldest first; one output row per input cell, blank cells give blank rows and warm-up rows #N/A.'
const PRICES: [string, string, string] = ['prices', 'Prices in date order, oldest first.', 'B2:B300']
const RETURNS: [string, string, string] = ['returns', 'Returns per period, oldest first (0.01 = 1%).', 'B2:B253']
const VALUES: [string, string, string] = ['values', 'Prices or portfolio values, oldest first.', 'B2:B253']
const PER_YEAR: [string, string, string, 'optional'] = ['per_year', 'Periods a year (default 252; 52 weekly, 12 monthly).', '252', 'optional']
const CONFIDENCE: [string, string, string, 'optional'] = ['confidence', 'Confidence level (default 0.95).', '0.95', 'optional']
const METHOD: [string, string, string, 'optional'] = ['method', '"hist" (historical, default) or "normal".', '"hist"', 'optional']

export const financeDescriptions: IFunctionInfo[] = [
  describe('DAYCOUNT', F, 'Days between two dates under a market day-count convention.', [
    ['start', 'Start date.', 'DATE(2024,1,31)'],
    ['end', 'End date.', 'DATE(2024,7,31)'],
    ['convention', `${CONVENTIONS}.`, '"30/360 US"'],
    ['holidays', 'Dates that are not business days (BUS/252 only).', 'H2:H20', 'optional'],
    ['end_is_maturity', 'TRUE if end is the maturity date (30E/360 ISDA: a February month end is then not moved to the 30th).', 'FALSE', 'optional'],
  ], 'Days between two dates under a day-count convention: the 30/360 count for the 30-day conventions, business days for BUS/252, actual days otherwise. Negative when end is before start.'),
  describe('YEARFRAC.CONV', F, 'Year fraction between two dates under a market day-count convention.', [
    ['start', 'Start date.', 'DATE(2024,1,31)'],
    ['end', 'End date.', 'DATE(2024,7,31)'],
    ['convention', `${CONVENTIONS}.`, '"ACT/ACT ISDA"'],
    ['frequency', 'Coupons a year for ACT/ACT ICMA (1, 2, 3, 4, 6 or 12; default 1).', '2', 'optional'],
    ['holidays', 'Dates that are not business days (BUS/252 only).', 'H2:H20', 'optional'],
    ['end_is_maturity', 'TRUE if end is the maturity date (30E/360 ISDA).', 'FALSE', 'optional'],
  ], 'Year fraction under ISDA/ICMA conventions. ACT/ACT ICMA lays notional coupon periods back from the end date. BUS/252 counts weekdays not in holidays from start (counted) to end (not counted), over 252.'),
  describe('BS.PRICE', F, 'Black-Scholes-Merton price of a European call or put.', [...OPTION_ARGS, DIVIDEND]),
  describe('BS.DELTA', F, 'Black-Scholes delta: change in option price per unit change in spot.', [...OPTION_ARGS, DIVIDEND]),
  describe('BS.GAMMA', F, 'Black-Scholes gamma: change in delta per unit change in spot.', [...OPTION_ARGS, DIVIDEND]),
  describe('BS.VEGA', F, 'Black-Scholes vega per 1 volatility point (1%).', [...OPTION_ARGS, DIVIDEND]),
  describe('BS.THETA', F, 'Black-Scholes theta: price change per year of time passing (per day with days_per_year).', [
    ...OPTION_ARGS,
    DIVIDEND,
    ['days_per_year', 'Give 365 (or 252) for theta per day; leave out for per year.', '365', 'optional'],
  ]),
  describe('BS.RHO', F, 'Black-Scholes rho per 1% change in the interest rate.', [...OPTION_ARGS, DIVIDEND]),
  describe('BS.IMPLIEDVOL', F, 'Volatility at which the Black-Scholes price equals a given price.', [
    ['type', '"call" or "put".', '"call"'],
    ['price', 'Observed option price.', '10.45'],
    ...OPTION_ARGS.slice(1, 4),
    OPTION_ARGS[5],
    DIVIDEND,
  ], 'Implied volatility by Brent\'s method; #NUM! when the price is outside the no-arbitrage bounds.'),
  describe('BOND.CONVEXITY', F, 'Convexity of a bond, consistent with DURATION and MDURATION.', [
    ['settlement', 'Settlement date.', 'DATE(2024,1,15)'],
    ['maturity', 'Maturity date.', 'DATE(2034,1,15)'],
    ['coupon', 'Annual coupon rate.', '0.05'],
    ['yld', 'Annual yield.', '0.06'],
    ['frequency', 'Coupons a year: 1, 2 or 4.', '2'],
    ['basis', 'Day count basis 0-4 (default 0).', '0', 'optional'],
  ], 'Convexity (1/P) d2P/dy2 of a bond redeemed at 100, on the same coupon times as DURATION. Price change for a yield change dy is about -MDURATION*dy + CONVEXITY/2*dy^2.'),
  describe('CAGR', F, 'Compound annual growth rate between two values.', [
    ['begin_value', 'Value at the start (> 0).', '100'],
    ['end_value', 'Value at the end (>= 0).', '150'],
    ['years', 'Years between them (> 0).', '3'],
  ]),
  describe('CAGR.RANGE', F, 'Compound annual growth rate from the first to the last value of a range.', [
    ['values', 'Values, one per period (blanks and text skipped).', 'B2:B10'],
    ['dates', 'Dates of the values; years are counted as days / 365.', 'A2:A10', 'optional'],
  ]),
  describe('XIRR.ROBUST', F, 'XIRR that falls back to a bracketing search when Newton\'s method fails.', [
    ['values', 'Cash flows, with at least one positive and one negative.', 'B2:B10'],
    ['dates', 'Dates of the cash flows; none before the first.', 'A2:A10'],
    ['guess', 'A rate near the answer (default 0.1); with several roots the one nearest the guess is returned.', '0.1', 'optional'],
  ]),
  describe('PAYBACK', F, 'Periods until cumulative cash flow turns positive, interpolated.', [
    ['cashflows', 'Cash flows, the first at time 0 (usually the investment).', 'B2:B10'],
    ['discount_rate', 'Discount flows at this rate per period (default 0).', '0.1', 'optional'],
  ], 'Periods until the cumulative cash flow first reaches zero, interpolated within the period; #N/A if it never does.'),
  describe('DISCOUNTED.PAYBACK', F, 'Periods until cumulative discounted cash flow turns positive.', [
    ['cashflows', 'Cash flows, the first at time 0.', 'B2:B10'],
    ['discount_rate', 'Discount rate per period.', '0.1'],
  ]),
  describe('WACC', F, 'Weighted average cost of capital.', [
    ['equity_value', 'Market value of equity.', '600'],
    ['debt_value', 'Market value of debt.', '400'],
    ['cost_of_equity', 'Required return on equity.', '0.1'],
    ['cost_of_debt', 'Pre-tax cost of debt.', '0.05'],
    ['tax_rate', 'Tax rate (the debt tax shield).', '0.25'],
  ]),
  describe('CAPM', F, 'Expected return under the capital asset pricing model.', [
    ['risk_free', 'Risk-free rate.', '0.04'],
    ['beta', 'Beta of the asset.', '1.2'],
    ['market_risk_premium', 'Market return minus the risk-free rate.', '0.055'],
  ]),
  describe('TA.RETURNS', F, 'Period returns of a price series, one row per price (the first is #N/A).', [
    PRICES,
    ['log', 'TRUE for log returns ln(p/p_prev); FALSE or left out for simple returns p/p_prev - 1.', 'FALSE', 'optional'],
  ], `Simple or log returns of a price series. ${TA_NOTE}`),
  describe('TA.SMA', F, 'Simple moving average over the last n prices, one row per price.', [PRICES, ['n', 'Window length (whole number >= 1).', '20']], `Mean of the last n prices. ${TA_NOTE}`),
  describe('TA.EMA', F, 'Exponential moving average, alpha = 2/(n+1), seeded with the SMA of the first n prices.', [PRICES, ['n', 'Period (whole number >= 1).', '20']], `Exponential moving average with alpha = 2/(n+1); the first value, at the n-th price, is the simple average of the first n prices. ${TA_NOTE}`),
  describe('TA.RSI', F, 'Relative strength index with Wilder\'s smoothing, one row per price.', [PRICES, ['n', 'Period (default 14).', '14', 'optional']], `RSI = 100 - 100/(1 + average gain / average loss), Wilder-smoothed after a first simple average of n changes; 100 when there are no losses. ${TA_NOTE}`),
  describe('TA.MACD', F, 'MACD line, signal and histogram: spills three columns, one row per price.', [
    PRICES,
    ['fast', 'Fast EMA period (default 12).', '12', 'optional'],
    ['slow', 'Slow EMA period (default 26).', '26', 'optional'],
    ['signal', 'Signal EMA period (default 9).', '9', 'optional'],
  ], `Columns: line = EMA(fast) - EMA(slow); signal = EMA of the line, seeded once enough line values exist; histogram = line - signal. ${TA_NOTE}`),
  describe('TA.BOLLINGER', F, 'Bollinger bands: spills middle, upper and lower columns, one row per price.', [
    PRICES,
    ['n', 'Window length (default 20).', '20', 'optional'],
    ['k', 'Band width in standard deviations (default 2).', '2', 'optional'],
  ], `Middle = SMA(n); upper/lower = middle +/- k times the population standard deviation of the window. ${TA_NOTE}`),
  describe('TA.ATR', F, 'Average true range with Wilder\'s smoothing, one row per price.', [
    ['high', 'High prices, oldest first.', 'B2:B300'],
    ['low', 'Low prices, the same size as high.', 'C2:C300'],
    ['close', 'Closing prices, the same size as high.', 'D2:D300'],
    ['n', 'Period (default 14).', '14', 'optional'],
  ], `True range max(H-L, |H-prev close|, |L-prev close|) (H-L on the first row); the first ATR is the simple average of the first n true ranges. ${TA_NOTE}`),
  describe('PERF.VOL', F, 'Annualised volatility: sample standard deviation of returns times sqrt(per_year).', [RETURNS, PER_YEAR]),
  describe('PERF.SHARPE', F, 'Annualised Sharpe ratio of periodic returns.', [
    RETURNS,
    ['risk_free', 'Annual risk-free rate (default 0), taken per period as risk_free / per_year.', '0.04', 'optional'],
    PER_YEAR,
  ], 'mean(r - risk_free/per_year) / STDEV.S(r - risk_free/per_year) * sqrt(per_year).'),
  describe('PERF.SORTINO', F, 'Annualised Sortino ratio: excess return over downside deviation.', [
    RETURNS,
    ['target', 'Annual target return (default 0), taken per period as target / per_year.', '0', 'optional'],
    PER_YEAR,
  ], 'mean(x) / sqrt(mean(min(0, x)^2)) * sqrt(per_year) with x = r - target/per_year; the downside deviation is taken over all periods.'),
  describe('PERF.MAXDRAWDOWN', F, 'Largest peak-to-trough fall of a value series, as a negative fraction.', [VALUES], 'Minimum of value / running maximum - 1 (e.g. -0.25 for a 25% fall); 0 when the values never fall.'),
  describe('PERF.DRAWDOWN', F, 'Drawdown at each point of a value series: spills one row per value.', [VALUES], 'value / running maximum - 1 at each value; blank cells give blank rows.'),
  describe('PERF.BETA', F, 'Beta of asset returns against market returns.', [
    ['asset_returns', 'Asset returns per period.', 'B2:B253'],
    ['market_returns', 'Market returns for the same periods (same size).', 'C2:C253'],
  ], 'Sample covariance / sample variance of the market; pairs with a blank on either side are skipped.'),
  describe('PERF.VAR', F, 'Value at risk of periodic returns, as a positive loss.', [RETURNS, CONFIDENCE, METHOD], '"hist": -PERCENTILE.INC(returns, 1 - confidence). "normal": -(mean + NORM.S.INV(1 - confidence) * STDEV.S).'),
  describe('PERF.CVAR', F, 'Conditional value at risk (expected shortfall), as a positive loss.', [RETURNS, CONFIDENCE, METHOD], '"hist": minus the mean of the returns at or below the VaR threshold. "normal": -(mean - STDEV.S * phi(z) / (1 - confidence)) with z = NORM.S.INV(confidence).'),
]
