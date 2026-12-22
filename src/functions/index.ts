import type { BaseFunction, IFunctionInfo, IFunctionNames } from '@univerjs/preset-sheets-core'
import { SafeImage } from './image'
import type { Ctor, FUniver } from '@univerjs/presets'
import { AiFunction, aiDescription, installAiWorkerBridge } from '../ai/formula'
import { installMarketWorkerBridge, marketDescriptions, StockHistory, StockQuote } from '../finance/market/functions'
import { FxConvert, fxDescriptions, FxRateFunction } from '../finance/market/fx'
import { fundamentalDescription, FundamentalFunction } from '../finance/market/fundamental'
import { installScriptFunctionWorkerBridge } from '../scripts/udf-engine'
import { installLinksWorkerBridge, XLink, xlinkDescription } from '../links/function'
import { Bigsheet, bigsheetDescription, installBigsheetWorker } from '../bigsheet/function'
import { FieldValue, fieldValueDescription, installLinkedWorkerBridge } from '../linked/function'
import { riskDescriptions, riskFunctions } from '../risk/functions'
import { installCircularity } from '../finance/circularity/hook'
import { installTimelineWorkerBridge, timelineDescriptions, timelineFunctions } from '../finance/timeline/functions'
import { AnchorArray, anchorArrayDescription } from './anchor-array'
import { Average } from './average'
import { Db } from './db'
import { Dollar } from './dollar'
import { Xmatch } from './xmatch'
import { installEngineGuard } from './engine-guard'
import { installOtherFormulaPositions } from './other-formula-trees'
import { fastFunctions } from './fast'
import { ByCol, ByRow, MapFunction, Reduce, Scan } from './eta-lambda'
import { Gamma, TDist } from './gamma'
import { Linest } from './linest'
import { Power } from './power'
import { installFormulaRewrites } from './rewrite-install'
import { installRecalcPerf } from './perf'
import { ValueToText } from './valuetotext'
import { Mirr, Xirr, Xnpv } from './xirr'
import { financeDescriptions, financeFunctions } from './finance'
import { scenarioDescriptions, scenarioFunctions } from '../finance/scenarios/functions'
import { CoupDayBs, CoupDays, CoupDaysNc, CoupNcd, CoupNum, CoupPcd, Duration, MDuration, Price, Yield } from './coupons'
import { YearFrac } from './yearfrac'
import { ForecastEts, ForecastEtsConfint, forecastEtsDescriptions, ForecastEtsSeasonality, ForecastEtsStat } from './forecast-ets'
import { GroupBy, groupPivotDescriptions, PivotBy } from './group-pivot'
import { installIfTextCondition } from './if-text'
import { Info, infoDescription } from './info'
import { IsOmitted, isOmittedDescription } from './isomitted'
import { Jis, jisDescription } from './jis'
import { Phonetic, phoneticDescription } from './phonetic'
import { installSqlWorkerBridge, Sql, sqlDescription } from './sql'
import { CubeValue, Measure, measureDescriptions } from './measure'
import { TrimRange, trimRangeDescription } from './trimrange'
import { UsDollar, usDollarDescription } from './usdollar'
import { WebService, webServiceDescription } from './webservice'

/**
 * Extension point for spreadsheet functions that the Univer core lacks or gets wrong.
 *
 * Formulas calculate in a Web Worker, so everything here is loaded twice:
 * once on the UI thread (src/univer/setup.ts) and once in the worker
 * (src/univer/worker.ts). Keep this module free of DOM and UI imports.
 *
 * Runtime imports come from `@univerjs/engine-formula` directly, not from the
 * `@univerjs/preset-sheets-core` barrel: the barrel also re-exports the UI
 * packages, which must not be pulled into the worker bundle.
 *
 * This file is the registry. Each function (or small family) lives in its own
 * file and exports its class and its autocomplete help; a name registered here
 * that Univer also implements replaces Univer's version.
 * `node scripts/function-audit.mjs` reports what this adds against Excel's list.
 */

/** Function classes to register with the formula engine, on both threads. */
export const customFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = [
  // Excel functions Univer declares but does not implement.
  [ForecastEts, 'FORECAST.ETS'],
  [ForecastEtsConfint, 'FORECAST.ETS.CONFINT'],
  [ForecastEtsSeasonality, 'FORECAST.ETS.SEASONALITY'],
  [ForecastEtsStat, 'FORECAST.ETS.STAT'],
  [Info, 'INFO'],
  [IsOmitted, 'ISOMITTED'],
  [Phonetic, 'PHONETIC'],
  [WebService, 'WEBSERVICE'],
  // IMAGE() loads only pictures the app already has (data:, blob:, its own origin), never other sites.
  [SafeImage, 'IMAGE'],
  // Excel functions Univer does not know at all.
  // ANCHORARRAY is what the spill operator (A1#) is rewritten to; see rewrite.ts.
  [AnchorArray, 'ANCHORARRAY'],
  // =AI(): asks Claude through the app's server; the rules live in src/ai/formula-policy.ts.
  [AiFunction, 'AI'],
  [Jis, 'JIS'],
  [PivotBy, 'PIVOTBY'],
  [Sql, 'SQL'],
  // Data-model measures (src/data/model/dax) in cells, over the same channel as SQL().
  [Measure, 'MEASURE' as IFunctionNames],
  [CubeValue, 'CUBEVALUE' as IFunctionNames],
  // Market data through the app's server; the provider is chosen there (docs/market-data.md).
  [StockHistory, 'STOCKHISTORY'],
  [StockQuote, 'STOCKQUOTE'],
  [FxRateFunction, 'FXRATE' as IFunctionNames],
  [FxConvert, 'FXCONVERT' as IFunctionNames],
  [FundamentalFunction, 'FUNDAMENTAL' as IFunctionNames],
  [TrimRange, 'TRIMRANGE'],
  [UsDollar, 'USDOLLAR'],
  // References to other workbooks ([Book2.xlsx]Sheet1!A1) read the link cache through this (src/links; rewrite.ts).
  [XLink, '__XLINK' as IFunctionNames],
  // Formulas over data sheets (=SUM(BigData!C:C)) run in the database through this (src/bigsheet; rewrite.ts).
  [Bigsheet, '__BIGSHEET' as IFunctionNames],
  // Linked data types (src/linked): FIELDVALUE, and what =A2.Price is rewritten to (rewrite.ts).
  [FieldValue, 'FIELDVALUE' as IFunctionNames],
  // Distributions for Monte Carlo (src/risk): their mean in a normal recalculation, a draw in each trial.
  ...riskFunctions.map(([ctor, name]) => [ctor, name as IFunctionNames] as [Ctor<BaseFunction>, IFunctionNames]),
  // Timeline periods for the calling cell's column (src/finance/timeline): PERIOD.START/END/DAYS/INDEX/FLAG/AT, FY, FQ.
  ...timelineFunctions.map(([ctor, name]) => [ctor, name as IFunctionNames] as [Ctor<BaseFunction>, IFunctionNames]),
  // Replacements for Univer functions whose results differ from Excel's (each file says how).
  // Found by the parity suite in tests/parity; they extend Univer's class and keep its help text.
  [GroupBy, 'GROUPBY'],
  [Average, 'AVERAGE'],
  [ByCol, 'BYCOL'],
  [ByRow, 'BYROW'],
  [Db, 'DB'],
  [Dollar, 'DOLLAR'],
  [Gamma, 'GAMMA'],
  [Linest, 'LINEST'],
  [MapFunction, 'MAP'],
  [Power, 'POWER'],
  [Reduce, 'REDUCE'],
  [Scan, 'SCAN'],
  [TDist, 'T.DIST'],
  [ValueToText, 'VALUETOTEXT'],
  [Mirr, 'MIRR'],
  [Xirr, 'XIRR'],
  [Xnpv, 'XNPV'],
  [YearFrac, 'YEARFRAC'],
  // The coupon schedule (coupons.ts): COUP*, PRICE, YIELD, DURATION, MDURATION.
  [CoupPcd, 'COUPPCD'],
  [CoupNcd, 'COUPNCD'],
  [CoupNum, 'COUPNUM'],
  [CoupDays, 'COUPDAYS'],
  [CoupDayBs, 'COUPDAYBS'],
  [CoupDaysNc, 'COUPDAYSNC'],
  [Price, 'PRICE'],
  [Yield, 'YIELD'],
  [Duration, 'DURATION'],
  [MDuration, 'MDURATION'],
  // The app's own finance functions (not Excel's): day counts, Black-Scholes, CAGR, XIRR.ROBUST, payback… (src/functions/finance).
  ...financeFunctions,
  // Live scenarios: SCENARIO() and SCENARIO.VALUE() (src/finance/scenarios; rewritten to the internal __SCENARIO… calls).
  ...scenarioFunctions,
  // Faster SUMIFS/COUNTIFS/…/XLOOKUP/MATCH/VLOOKUP over large ranges, same results (src/functions/fast).
  ...fastFunctions,
]

/**
 * The functions to register on a thread. `fast: false` leaves out the fast lookup replacements
 * (src/functions/fast), so the stock Univer versions calculate, for before/after comparisons.
 */
export function formulaFunctions({ fast = true }: { fast?: boolean } = {}): Array<[Ctor<BaseFunction>, IFunctionNames]> {
  if (fast) return customFunctions
  const replaced = new Set(fastFunctions.map(([ctor]) => ctor))
  // Corrections the fast versions extend stay in place without them (XMATCH search mode -2, src/functions/xmatch.ts).
  return [...customFunctions.filter(([ctor]) => !replaced.has(ctor)), [Xmatch, 'XMATCH']]
}

/** Help text shown in formula autocomplete and the function picker (UI thread only). */
export const customFunctionDescriptions: IFunctionInfo[] = [
  ...forecastEtsDescriptions,
  infoDescription,
  isOmittedDescription,
  phoneticDescription,
  webServiceDescription,
  jisDescription,
  anchorArrayDescription,
  aiDescription,
  ...groupPivotDescriptions,
  sqlDescription,
  ...measureDescriptions,
  ...marketDescriptions,
  ...fxDescriptions,
  fundamentalDescription,
  trimRangeDescription,
  usDollarDescription,
  xlinkDescription,
  bigsheetDescription,
  fieldValueDescription,
  ...riskDescriptions,
  ...financeDescriptions,
  ...timelineDescriptions,
  ...scenarioDescriptions,
]

export interface FormulaExtensionContext {
  univerAPI: FUniver
  thread: 'main' | 'worker'
  /** Recalculation speed-ups (src/functions/perf), on the calculating thread only. Default on; off for before/after measurements. */
  perf?: boolean
}

/** Runs once per thread after the engine starts, for anything that needs the live API. */
export function installFormulaExtensions({ univerAPI, thread, perf = true }: FormulaExtensionContext): void {
  // On both threads: the worker calculates cell formulas, but either side may evaluate one.
  installEngineGuard(univerAPI)
  // Conditional-format and validation formulas sit at their own cells: no false circular references, ROW() is right.
  installOtherFormulaPositions()
  // Constructs Excel accepts and Univer's parser does not (A1#, a LAMBDA named by LET…) are rewritten on the way in.
  installFormulaRewrites(univerAPI)
  // IF("FALSE",…) and IF("",…): text conditions as Excel reads them.
  installIfTextCondition(univerAPI)
  // Cell formulas calculate in the worker; that is where recalculation is made faster.
  if (thread === 'worker' && perf) installRecalcPerf(univerAPI)
  // =SQL() in the worker reaches the database (owned by the UI thread) over a port it is handed.
  if (thread === 'worker') installSqlWorkerBridge()
  // =AI() in the worker sends its questions to the UI thread, which holds the consent and call-cap rules.
  if (thread === 'worker') installAiWorkerBridge()
  // STOCKHISTORY/STOCKQUOTE in the worker ask the UI thread, which fetches from the server and keeps the saved data.
  if (thread === 'worker') installMarketWorkerBridge()
  // Custom functions written in scripts (@customfunction): defined and called from the UI thread, run in the script sandbox.
  if (thread === 'worker') installScriptFunctionWorkerBridge(univerAPI)
  // References to other workbooks: the UI thread posts the link cache (src/links) to the worker.
  if (thread === 'worker') installLinksWorkerBridge()
  // Data sheets: the UI thread posts which sheets are data sheets and hands over a port to the database.
  if (thread === 'worker') installBigsheetWorker(univerAPI)
  // Linked data types: the UI thread posts the Stocks/Geography entities FIELDVALUE reads.
  if (thread === 'worker') installLinkedWorkerBridge()
  // Timelines: the UI thread posts the timeline definitions PERIOD.*, FY and FQ read.
  if (thread === 'worker') installTimelineWorkerBridge()
  // Circular groups: convergence statistics, and loops cut by a circuit breaker calculate with iteration off.
  if (thread === 'worker') installCircularity(univerAPI)
}
