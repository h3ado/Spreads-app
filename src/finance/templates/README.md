# Finance templates and model builders (`src/finance/templates/`)

Two kinds of thing live here:

- **Fixed templates** (`dcf.ts`, `lbo.ts`, `loan.ts`, `dated-cash-flows.ts`): workbook snapshots
  built in code with `builder.ts` (`WorkbookBuilder`, `SheetBuilder`, `cellStyle`, `FMT`), opened as
  a new workbook from Finance › Templates or New from Template (`index.ts` `FINANCE_TEMPLATES`).
- **Guided builders** (`three-statement.ts`): a dialog (Finance › Build Model, lazy chunk
  `ui/host.tsx`) that writes a model into the *open* workbook as ONE undo step. The catalog entry
  (`catalog.ts`, `BUILDER_TEMPLATES`) and the gallery entry (`FINANCE_BUILDERS`: a blank workbook,
  then the dialog via `launchModelBuilder`) open the builder too.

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
