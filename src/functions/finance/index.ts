import type { BaseFunction, IFunctionInfo, IFunctionNames } from '@univerjs/engine-formula'
import type { Ctor } from '@univerjs/presets'
import { describe, FunctionType } from '../helpers'
import { BsDelta, BsGamma, BsImpliedVol, BsPrice, BsRho, BsTheta, BsVega } from './black-scholes'
import { BondConvexity } from './convexity'
import { DayCount, YearFracConv } from './daycount'
import { Cagr, CagrRange, Capm, DiscountedPayback, Payback, Wacc, XirrRobust } from './returns'

/**
 * The app's own finance functions (not in Excel): day-count conventions, Black-Scholes,
 * bond convexity, growth rates, robust XIRR, payback, WACC and CAPM. Each file documents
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
]
