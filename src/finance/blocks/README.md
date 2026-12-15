# Model blocks (`src/finance/blocks/`)

Guided blocks that write ordinary formulas into the open workbook on a timeline, each as ONE undo
step: Finance › Build Model › **Debt Schedule…** and **Distribution Waterfall…** (dialogs in
`ui/`, opened by the model-builder host `../templates/ui/host.tsx`, CSS prefix `msb-`). Inputs are
named cells (blue), everything else black formulas, links to other sheets green.

| File | What |
| --- | --- |
| `common.ts` | Timeline choice (existing / new, written with the block), placement (new sheet / a cell; never writes over anything), free sheet names and name prefixes (`Debt`, `Debt2`…), the row planner `RowPlan`, `writeBlock` (sheet, cells, new timeline, cells on other sheets, names, spreadsheet tests: one undo step). |
| `link.ts` | `ModelLink`: a three-statement model's timeline, sheets and rows. `linkOf(model)` from `buildThreeStatement`'s result; `findModels(api, unitId)` finds models by sheet names (`IS`/`BS`/`CF`/`Schedules`, or `… 2`) and row labels; `linked` once a debt schedule feeds it. |
| `debt.ts` | `buildDebtSchedule(api, options, { checks? })`, `defaultDebtOptions`, `debtProblem`, `previewDebt`. |
| `waterfall.ts` | `buildWaterfall(api, options, { checks? })`, `defaultWaterfallOptions`, `waterfallProblem`, `previewWaterfall`. |

Both calculate in the timeline's forecast periods when it has actuals (a model), else in every
period. Undo History labels: "Build debt schedule", "Build distribution waterfall".

## Debt schedule

Tranches in seniority order: `term` (amortising: % of the original amount, opening + drawdowns, per
period; or a fixed amount), `bullet` (repaid in full in its maturity period), `revolver` (at most
one). Each has an opening balance, a fixed rate or a margin over the base-rate row (blue, per
period), interest on the opening or the average balance, optional PIK (on the opening balance,
capitalised), an optional upfront fee (paid when drawn — for the revolver, % of the limit in the
first period — and amortised straight-line by time into interest expense), an optional further
drawdown, and (term/bullet) an optional cash-sweep %. Day count: `PERIOD.DAYS("<timeline>")` ÷
`DaysInYear` (the model's name when linked, else `Debt_DaysInYear`).

Per period:

```
cash before debt flows = opening cash + cash flow available (input row)  − cash interest − fees paid      (standalone)
                       = CF opening cash + operating + investing + equity flows + PIK + fee amortisation − fees paid   (linked)
cash after scheduled   = cash before + term drawdowns − scheduled repayments (each MIN(balance, schedule))
revolver drawn         = MIN(limit − opening, MAX(0, MinCash − cash after scheduled))
revolver repaid        = MIN(opening, MAX(0, cash after scheduled − MinCash))
excess                 = MAX(0, cash after scheduled + drawn − repaid − MinCash)
sweep (tranche k)      = MIN(balance after its scheduled repayment, sweep%_k × (excess − sweeps of earlier tranches))
cash after debt flows  = cash after scheduled + drawn − repaid − sweeps
```

Average-balance interest is `IF(CircBreaker=1, AVERAGE(opening, closing), opening) × rate × days ÷
DaysInYear` when the workbook has a `CircBreaker` name (the result says `breaker: true`); without
one it is opening-balance interest and the sheet says so. Opening-balance interest is never
circular: interest reads only last period's closing balance. Iteration settings are not touched.

Outputs per tranche (`rows['t<i>.<line>']`): `opening draws pik mandatory sweep repayments closing
rate cashInterest feesPaid feeAmort unamortised undrawn` (those that apply); totals `totals.debt`,
`totals.cashInterest`, `totals.pik`, `totals.feeAmort`, `totals.interest`, `totals.unamortised`,
`totals.carrying`, `totals.netDebt`, `totals.leverage` (net debt ÷ annualised EBITDA, "n/a" when
EBITDA ≤ 0), `totals.cover` (EBITDA ÷ cash interest); cash lines `cash.*`; checks `check.*`.
Names: `Debt_MinCash`, `Debt_<Tranche>_Opening/_Rate|_Margin/_PIKRate/_Amortisation/_Maturity/_Fee/
_FeeYears/_Sweep/_Limit` (inputs), `Debt_<Tranche>_Closing/_Interest`, `Debt_Total`, `Debt_Interest`,
`Debt_NetDebt`, `Debt_BaseRate`, `Debt_CashFlow` (rows).

### Linked into a three-statement model

`options.link = linkOf(model)` (or one of `findModels`): the block uses the model's timeline,
reads its CF (opening cash, operating, investing, share issuance, dividends) and IS EBITDA, and in
the same undo step rewrites the model's Schedules rows in the forecast columns:

- Drawdowns ← cash draws + revolver draws + PIK + fee amortisation − fees paid,
- Repayments ← −(all repayments),
- Interest expense ← total interest expense (cash + PIK + fee amortisation),

relabelled "(from Debt)"; the term-loan drivers on Assumptions are relabelled "not used". The
model's own roll-forward (closing = opening + drawdowns + repayments → BS debt, drawdowns +
repayments → CF financing, interest → IS) is unchanged, so it still balances by construction: every
non-cash item (PIK, fee amortisation) is in both interest (through net income) and the debt
movement, and fees paid leave cash and reduce carrying debt. The BS shows debt net of unamortised
fees. Two check rows (and spreadsheet tests): BS debt − the schedule's carrying amount, and CF
ending cash − cash after debt flows; both 0 when the tranches open at the model's last actual debt
(the dialog fills that in). The first period's cash comes from the model, so interest on the
opening balance keeps the model free of circular references.

## Distribution waterfall

Inputs: deals' contribution and distribution rows (blue, per period) and the GP's share of
contributions — or LP/GP commitments called in one period and one exit's proceeds; preferred
return (`annual`: simple within a fiscal year, compounded at its end; `irr`: `(1+r)^(days/365)`,
XIRR's convention); catch-up share (0 = none, else more than the carry); carry; optional second
tier (IRR hurdle + carry). Per waterfall unit (`fund`, or `deal<i>` for American):

```
due before        = due after last period × growth + contributions      (hurdle account; 'annual' adds accrued pref separately)
tiers 1+2  t12    = MIN(distributions, due before);  return of capital = MIN(t12, capital not yet returned); pref = t12 − ROC
tier 3 catch-up   = MIN(distributions − t12, MAX(0, (carry × investor profit to date − (1 − carry) × GP carry to date) / (catch-up − carry)))
tier 4 split      = rest (or, with a second tier, MIN(rest, MAX(0, second-hurdle account − investor amounts so far) / (1 − carry)))
tier 5 split      = rest − tier 4
check             = tiers − distributions (masked to 0 within the tolerance)
```

Investor amounts go to LPs and the GP pro rata (GP share); the GP also gets catch-up × catch-up
share and each split × its carry. European: one unit over the fund's totals; American: one unit
per deal, tiers summed into `all.*`. Rows: `lp.<tier>`, `lp.total`, `gp.<tier>`, `gp.total`,
`gp.carry`, `check`, `cum.lp/gp/carry`, `lp.contributions`, `lp.flow`, `gp.flow`; results (first
period column): `res.lpIrr`, `res.gpIrr` (XIRR on the timeline's End dates, "n/a" without a sign
change), `res.lpMoic`, `res.gpMoic`, `res.gpCarry`. Names `WF_PrefRate`, `WF_CatchUp`, `WF_Carry`,
`WF_Hurdle2`, `WF_Carry2`, `WF_GPShare`, `WF_LP_IRR`, `WF_GP_IRR`, `WF_LP_MOIC`, `WF_GP_MOIC`,
`WF_GP_Carry`, rows `WF_LP_Distributions`, `WF_GP_Distributions`, `WF_Check`.

## Tests

`tests/finance/debt.test.ts`, `tests/finance/waterfall.test.ts` (hand-checked figures, undo, the
integrity checks find nothing), e2e `tests/e2e/flows/debt-waterfall.spec.ts`, axe scans of both
dialogs in `axe.spec.ts`.
