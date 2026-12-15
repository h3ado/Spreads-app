# Finance templates and model builders (`src/finance/templates/`)

Two kinds of thing live here:

- **Fixed templates** (`loan.ts`, `dated-cash-flows.ts`): workbook snapshots
  built in code with `builder.ts` (`WorkbookBuilder`, `SheetBuilder`, `cellStyle`, `FMT`), opened as
  a new workbook from Finance › Templates or New from Template (`index.ts` `FINANCE_TEMPLATES`).
- **Guided builders** (`three-statement.ts`, `dcf.ts`, `comps.ts`, `lbo.ts`): a dialog (Finance ›
  Build Model, lazy chunk `ui/host.tsx` + `ui/valuation-dialogs.tsx`) that writes a model into the
  *open* workbook as ONE undo step. The catalog entries (`catalog.ts`, `BUILDER_TEMPLATES`) and the
  gallery entries (`FINANCE_BUILDERS`: a blank workbook, then the dialog via `launchModelBuilder`)
  open the builders too. The former fixed DCF and LBO workbooks are gone (the risk tests keep the
  old DCF as `tests/risk/dcf-fixture.ts`).

Colour convention everywhere: inputs blue on a light fill, formulas black, links to other sheets
green (`readsOtherSheet`), finance number formats.

## Three-statement model builder

`buildThreeStatement(univerAPI, options, { checks? })` → `Promise<ThreeStatementModel>`.
Undo History label: "Build three-statement model". Throws (changing nothing) on bad options
(`optionsProblem`) or a timeline without an actual period before its forecast.

Files: `three-statement-plan.ts` (pure layout: every cell, names, check rows, tests; the
example historicals), `three-statement.ts` (timeline, free names, the mutations, the returned
map), `three-statement-info.ts` (catalog text), `ui/host.tsx` + `ui/model-builder.css` (dialog,
CSS prefix `msb-`).

### Layout

Five sheets, `Assumptions`, `IS`, `BS`, `CF`, `Schedules` (a second model gets `IS 2`… and names
`Revenue_2`…). All use the timeline's columns: labels in the timeline's anchor column, one column
per period. A new timeline (name `Model`, or `Model2`…) is written on Assumptions at A4 (header
block rows 4–10); the other sheets (and Assumptions, for an existing timeline) show Period ending /
Fiscal year / A/F rows linked to the timeline's header. Period days come from the header's Days row.

- **Assumptions**: Settings (`DaysInYear` 365, `CheckTolerance` 1e-6, one cell in the first period
  column); Forecast drivers, one row per driver, blue in forecast columns (pre-filled from the
  dialog; annual rates converted to the per-period equivalent `(1+g)^(months/12)−1`); Historical
  figures, blue in actual columns (example figures that balance, or blank), costs positive.
- **IS**: Revenue, COGS, Gross profit, SG&A, R&D, EBITDA, D&A, EBIT, Interest expense, Pre-tax
  income, Income tax (on positive pre-tax income), Net income. Costs negative; subtotals add up.
- **Schedules**: revenue build (units × price, when chosen); PP&E roll-forward (opening, capex =
  % revenue, depreciation = % opening × days/DaysInYear or straight line on cost capped at net
  book value, closing); working capital (AR = revenue × DSO ÷ period days, inventory and AP on
  COGS × DIO/DPO ÷ days, NWC); term loan (opening, drawdowns, repayments capped at the balance,
  closing, interest on opening or average balance × days/DaysInYear); equity (share capital and
  retained-earnings roll-forwards: + net income, − dividends = payout × positive net income);
  Net debt.
- **BS**: Cash, AR, Inventory, Total current assets, PP&E net, **Total assets**; Accounts
  payable, Debt, Total liabilities; Share capital, Retained earnings, Total equity, **Total
  liabilities and equity**; Checks: *Balance check* (assets − (liabilities + equity)) and *Cash
  check* (BS cash − CF ending cash), shown as 0 within `CheckTolerance`, red (conditional
  formatting, `#9C0006` on `#FFC7CE`) when not.
- **CF** (indirect, from the second period): net income, D&A add-back, working-capital changes from
  the BS, operating; capex, investing; debt drawn/(repaid), share issuance, dividends, financing;
  net change, opening cash (previous BS cash), **Ending cash**; Free cash flow (operating + capex).
  Actual periods derive capex, debt flow, issuance and dividends from the BS movements.

Actual columns read Assumptions' historicals; forecast columns are one relative formula per row
(the `forecast-break` lint and the model check stay quiet).

### Why it balances

Cash is the only balance not driven by its own schedule, and it is the CF's ending cash. Every
other balance-sheet movement in a forecast period is a CF line (or net income/dividends through
retained earnings, or D&A/capex through PP&E), so ΔAssets = Δ(Liabilities + Equity) in every
forecast period: the forecast balances whenever the last actual period does. Actual periods
balance when the historicals do (the check row and the spreadsheet test say so).

### Returned map (`ThreeStatementModel`)

```ts
const m = await buildThreeStatement(univerAPI, { ...defaultOptions(), unitId })
m.sheets.schedules.id / .name              // per sheet key: assumptions | is | bs | cf | schedules
m.timeline                                  // { name, sheetId, labelColumn, columns, actualColumns, forecastColumns }
m.rows.is.ebitda                            // 0-based row of a line (keys below)
m.a1('cf', 'fcf', 3)                        // "CF!E41"
m.names                                     // { revenue: 'Revenue', ebitda, netIncome, fcf, netDebt, balanceCheck, cashCheck, daysInYear, checkTolerance }
m.debt                                      // { sheetId, rows: { opening, drawdowns, repayments, closing, interest } } | null
m.tests                                     // spreadsheet-test rule ids
m.scenarioDrivers                           // names of driver cells offered as scenario inputs
```

Row keys — IS: `revenue cogs grossProfit sga rnd ebitda da ebit interest pretax tax netIncome`;
BS: `cash ar inventory currentAssets ppe totalAssets ap debt totalLiabilities shareCapital retained
totalEquity totalLiabilitiesEquity balanceCheck cashCheck`; CF: `netIncome da changeAr
changeInventory changeAp operating capex investing debtFlow shareIssuance dividends financing
netChange openingCash endingCash fcf`; Schedules: `units price revenue ppeOpening capex
depreciation ppeClosing ppeCost ar inventory ap nwc debtOpening drawdowns repayments debtClosing
interest shareCapitalOpening shareIssuance shareCapital reOpening reNetIncome dividends retained
netDebt`; Assumptions: drivers `revenueGrowth volumeGrowth priceGrowth cogsPercent sgaPercent
sgaGrowth rndPercent rndGrowth capexPercent depreciationRate usefulLife dso dio dpo newBorrowing
repayment interestRate taxRate payout shareIssuance`, settings `daysInYear checkTolerance`,
historicals `hist…`. Optional lines (R&D, debt, price × volume…) are absent when not built.

Named outputs are whole rows over the period columns (`FCF` and `CashCheck` from the second
period). Later builders (debt/revolver, valuation) should add their rows below a sheet's last row
(`Math.max(...Object.values(m.rows.schedules)) + 2`) and link into the model's lines rather than
rewrite them; a revolver or cash sweep that feeds interest back makes average-balance interest
circular (iterative calculation needed).

### Scenarios

"Register the key drivers as scenario inputs" names each forecast cell of the key drivers
(`RevenueGrowth_F1`… or `VolumeGrowth_F1`/`PriceGrowth_F1`…, `COGSPercent_F1`…, `SGAPercent_F1`…)
inside the build step, then adds them to the workbook's scenario set (creating Base/Bull/Bear) via
`registerScenarioInputs` in `src/finance/scenarios/index.ts` — a second undo step. Disabled when
that would pass the set's 60-input limit (e.g. monthly forecasts).

### Spreadsheet tests

Two `equals 0` rules (tolerance 1e-6) on the BS check rows, added through `checksStore()`
(`src/checks/current.ts`) inside the build step; none when the tests feature is not running.

## Valuation builders: DCF, trading comps, LBO

Finance › Build Model › DCF… / Trading Comps… / LBO… (commands `finance.build.dcf|comps|lbo`), the
Templates entries and the gallery. Each dialog starts from defaults that build a realistic example,
validates as you type (`dcfOptionsProblem`, `compsOptionsProblem`, `lboOptionsProblem`; Build is
off while the preview line shows a problem) and builds ONE undo step: "Build DCF valuation", "Build
trading comps", "Build LBO model". A second build gets `DCF 2` and names ending `_2`.

Files: `valuation-kit.ts` (row planner `RowPlan`/`renderRows`, cell styles, `writeValuationPlan`:
sheets, timeline, cells, names, red check highlights, grids, the Audit button — all inside one undo
group), `dcf.ts`, `comps.ts`, `lbo.ts` + `lbo-debt.ts`, `linked-model.ts` (a three-statement model to
link to), `audit-button.ts`, `valuation-info.ts` (catalog text), `ui/valuation-dialogs.tsx`.
Inputs blue, formulas black, links green, as everywhere. Every built model checks clean with the
integrity rules and the model check (tests/finance/valuation.test.ts).

```ts
const dcf = await buildDcf(univerAPI, { ...defaultDcfOptions(), unitId }, deps?)    // DcfModel
const comps = await buildComps(univerAPI, { ...defaultCompsOptions(), unitId }, deps?)
const lbo = await buildLbo(univerAPI, { ...defaultLboOptions(), unitId }, { debtBlock? , ...deps })
dcf.rows.perShare; dcf.valueColumn; dcf.a1('perShare') // "DCF!B81"; dcf.a1('fcf', 3)
dcf.names.valuePerShare                                // "DCF_ValuePerShare"
dcf.grids.waccGrowth.values                            // the computed grid (GridResult)
```

`deps` (`WriteDependencies`): `sensitivity` (default: `computeSensitivityGrid` from
src/finance/scenarios, the what-if scratch evaluator; `null` leaves the grids out with a note) and
`auditButton` (default: `audit-button.ts` through the objects feature; `null` for none).

### DCF (`dcf.ts`, sheet `DCF`)

- **Timeline.** Standalone: a new timeline `DCF` at A4 of the sheet, one base (actual) period then
  the forecast; linked: the three-statement model's timeline (header lines linked to it). The base
  period is the last actual one.
- **Settings**: valuation date (default the base period's end), `DCF_MidYear` (1/0, a live switch),
  months in a period, periods a year (annualises the final period), days in a year (dates basis).
- **WACC**: `CAPM(rf, beta, ERP)`; after-tax cost of debt; target D/(D+E) or market values;
  `WACC(E, D, Ke, Kd, t)` = `DCF_WACC`.
- **Free cash flow** per forecast period: standalone — revenue (base input × (1+growth)), EBITDA
  (margin), D&A, EBIT, taxes on EBIT (`-MAX(0,EBIT)×t`), NOPAT, + D&A, capex, NWC (% of revenue, base
  input), −ΔNWC, unlevered FCF (`DCF_FCF`); linked — EBITDA, D&A from IS, the tax rate from
  Assumptions, capex from CF, ΔNWC = the CF's three working-capital lines; the model's currency and
  unit are used (`modelUnits`).
- **Discounting** (per forecast period): share of the period after the valuation date
  `MAX(0,MIN(1,(End−MAX(Start−1,VD))/Days))` (a stub when the date falls inside it); years counted
  — periods basis `share × months/12 × Days/(End+1−EDATE(End+1,−months))` (a timeline stub counts
  pro rata), dates basis `(End−MAX(Start−1,VD))/DaysInYear`; discount time to the period end
  (running sum, 0 at the base); time used = end − half the period when mid-year is on; factor
  `1/(1+WACC)^t`; PV = FCF × share × factor.
- **Terminal value**: Gordon `IF(WACC>g, FCF_N×PPY×(1+g)/(WACC−g), NA())` discounted with the final
  period's time used (mid-year adjusted); exit multiple `EBITDA_N×PPY×multiple` discounted from the
  final period end. Cross-checks: EV/EBITDA implied by the Gordon value; growth implied by the exit
  value `(TV×WACC−FCF)/(TV+FCF)`; revenue `CAGR()` over the forecast.
- **EV → equity** in two columns (perpetuity growth | exit multiple): Σ PV + PV of TV = EV
  (`DCF_EV`, `DCF_EV_Exit`); − net debt (input, or the model's `NetDebt` row at the base period) −
  non-controlling interests + associates = equity (`DCF_EquityValue…`); ÷ diluted shares = value per
  share (`DCF_ValuePerShare`, `DCF_ValuePerShare_Exit`); TV share of EV.
- **Checks** (TRUE/FALSE, red when FALSE): WACC > g; TV share ≤ the warning level (85%); exit
  multiple implies growth < WACC.
- **Football field**: low / base / high value per share per method (low and high = the grid's MIN
  and MAX).
- **Grids** (values, written by the build): `DCF_WACC` (±1% around the WACC, 5 rows) × terminal
  growth (±1%) and × exit multiple (±2x); a status cell says "Up to date (computed …)" while the two
  inputs still equal the values beside it, "Out of date…" after.

Row keys: `valuationDate midYear months perYear daysInYear? riskFree beta erp costOfEquity
preTaxDebt shieldTax afterTaxDebt debtWeight equityWeight|equityMarket debtMarket wacc` (scalars),
standalone drivers `growth margin daPct capexPct nwcPct taxRate`, lines `revenue ebitda da ebit
taxRate(linked) taxes nopat addBack capex nwc(standalone) changeNwc fcf share length tEnd t df pv`,
`tg multiple finalFcf finalEbitda revenueCagr tvGordon tvExit impliedMultiple impliedGrowth dfGordon dfExit
pvFcf pvTv ev netDebt minorities associates equity shares perShare tvShare tvShareLimit checkWacc
checkTvShare checkImplied ffGordon ffExit audit`.

### Trading comps (`comps.ts`, sheet `Comps`, no timeline)

Peer table (inputs first, then calculations): company, ticker, share price (typed, or
`=Sheet1!A2.Price` from a Stocks linked-data cell: the dialog offers the Stocks cells in the
selection), diluted shares, net debt, revenue / EBITDA / EPS LTM and NTM; market cap, EV; EV/Revenue,
EV/EBITDA, P/E (LTM, NTM) as `IF(AND(ISNUMBER(x),x>0),num/x,"n.m.")`. Statistics per multiple —
maximum, 75th percentile (`PERCENTILE.INC`), median, mean, 25th percentile, minimum, count — leave
the text "n.m." out as Excel does; "n.m." when no peer counts. The target's row (same columns), then
the implied valuation for each chosen multiple: 25th / median / 75th percentile multiple × the
target's metric → implied EV and value per share (EV multiples: (EV − net debt) ÷ shares; P/E:
EPS × multiple, EV = per share × shares + net debt), and the range over the chosen methods (low /
median / high, football-field-ready). Names: `Comps_Median_EV_EBITDA_NTM`… (six), `Comps_PerShare_Low
/ _Mid / _High`. `CompsModel` gives `peerRows`, `targetRow`, `statRows`, `impliedRows`, `columns`.

### LBO (`lbo.ts`, sheet `LBO`)

Timeline `LBO`: one actual (LTM) period — the deal closes at its end — then the holding periods
(or a three-statement model's timeline). Transaction (close and exit dates from the timeline,
periods a year, LTM EBITDA, entry multiple `LBO_EntryMultiple`, purchase EV, fees %, cash to the
balance sheet = minimum cash, exit multiple `LBO_ExitMultiple`, check tolerance); tranche inputs
(the debt block's); uses (EV, fees, cash; total) and sources (each tranche = entry EBITDA × its
multiple, sponsor equity = the balance `LBO_SponsorEquity`; total) and `Check: sources less uses`
(0, `LBO_SourcesUsesCheck`). Operations (own drivers, or linked rows): revenue, EBITDA, D&A, EBIT,
interest (from the debt block), pre-tax, tax, net income, + D&A, capex, ΔNWC = cash flow available
for debt repayment. Debt schedule (the block). Credit statistics: debt / EBITDA and net debt / EBITDA
(EBITDA a year), interest cover (`"n.m."` without interest). Exit: final EBITDA a year × exit multiple
− (debt − cash) at exit = proceeds (`LBO_ExitEquity`); sponsor cash flows on the period-end dates
(−equity at close, proceeds at the exit date, 0 between); `LBO_IRR` = XIRR on the dates,
`LBO_IRR_Periods` = (1+IRR)^periods a year − 1, `LBO_MOIC` = proceeds ÷ equity. Checks: debt never
negative (every tranche), cash never negative, sources = uses. Grid: `LBO_IRR` over entry × exit
multiple (±1x in 0.5x steps).

### The debt seam (`lbo-debt.ts`)

`buildLbo(api, options, { debtBlock })` takes any `DebtBlockBuilder`:
`(context: DebtBlockContext) => DebtBlock`. The context gives the tranches (`TrancheOptions`: name,
multiple of EBITDA, rate, amortisation % a year, sweep %), the base and forecast period indexes and
`refs` (A1 text for formulas: `at(key, p)`, `value(key)`, `amount(i)` = the tranche's sources cell,
`cashFlow(p)`, `minimumCash()`, `perYear()`). The block returns `inputs` (scalar rows), `schedule`
(period rows) and `keys` the LBO reads: `multiple(i)`, `closing(i)`, `interest` (positive), `debt`
(outstanding, base period too), `cash` (base = cash at close), `repayment`. `simpleDebtBlock`:
mandatory amortisation `-MIN(opening, original × % ÷ periods a year)`, a sweep of the cash left after
mandatory repayments and minimum cash, applied in tranche order, interest on opening balances (no
circularity). To use src/finance/blocks/debt.ts, pass an adapter that maps `buildDebtSchedule`'s
rows to these keys.

### Linking to a three-statement model (`linked-model.ts`)

`linkedModelOf(model)` (from `buildThreeStatement`'s result) or `findThreeStatementModels(api,
unitId)` (by the names `EBITDA`, `FCF`, `NetDebt`, `DaysInYear` with the model's suffix, and the
labels it writes) → `LinkedModel` { sheets, lines (revenue, ebitda, da, capex, changeAr,
changeInventory, changeAp, taxRate, netDebt), timelineName }. Pass it as `source: { kind: 'linked',
model }`.

### Audit this model

Each sheet has an "Audit this model" line and a form-control button beside it whose action is the
command `ai-assistant.audit-model` (Formulas › AI Review › Audit Model); inserted with the objects
controller inside the build's undo step.
