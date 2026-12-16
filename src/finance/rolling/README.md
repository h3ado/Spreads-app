# Rolling forecast (`src/finance/rolling/`)

Finance › Planning › **Rolling Forecast ▾**, for a model on a timeline with Actual and Forecast periods.

| File | What |
| --- | --- |
| `model.ts` | Pure: settings reader, archive columns, `accuracyPoints`, `ape` / `mape`, `growthPattern`, `trailingGrowth`, `parsePastedActuals`. |
| `service.ts` | `RollingService` (headless): `preview`, `rollForward` (ONE undo step), `archiveRows`, `buildReport`, `driverProposals`, `applyProposals`. |
| `store.ts` | The `SHEET_FIN_ROLLING_PLUGIN` keyed store (eager): `timeline:<id>` → kept horizon, archive/report sheet ids, roll log. |
| `xlsx.ts` | `.xlsx` part `urn:spreadsheet-app:rolling` (via `../budgets/planning-parts.ts`). |
| `index.ts` | `installRollingForecast`: commands, ribbon, `window.__rolling`. |
| `ui/RollingDialogs.tsx` | Lazy: Roll Forward One Period, Re-forecast Drivers (`roll-` CSS). |

## Roll forward one period

The period rolled is the timeline's first Forecast period (Actual periods must come first).

1. Actuals: a labels column + a numbers column (any sheet: a query's or bank import's output, a
   period column of an SEC financials sheet) or pasted `label<TAB>number` lines. Matched to the
   model's lines by label with the variance tool's `matchLabels` (exact, then case- and
   punctuation-insensitive). Model lines: a text label in the timeline's label column and a number
   or formula in the period's column, on the timeline's sheet (below the header) and on other
   sheets when it is the workbook's only timeline. The preview lists each line; any can be left out.
2. Archive (hidden sheet "Forecast archive", a long table): per roll and line, the forecast for
   the closed period (lead 1, with its formula as text and a live `=Sheet!E10` link to the actual)
   and the values forecast for the next periods (leads 2…12: "what was forecast when").
3. Shared formulas that include a replaced cell are written out first; the matched cells become
   the actual numbers in blue (input convention). Lines without an actual keep their formulas.
4. `actualsThrough` moves to the period's end (`updateTimeline`).
5. Horizon: when kept (default: the number of forecast periods before the first roll), one period is
   added at the end (`shiftColumns`), and every model row's last column is copied into it —
   formulas moved one column (`shiftFormula`), numbers copied, styles kept. Other model sheets get a
   column inserted when something sits to the right of the periods.

All of it is one undo step. Forecast periods keep formulas, so the integrity checks find no forecast
hard-codes (tested).

## Forecast vs Actual

"Forecast vs Actual" sheet, rebuilt on demand as one undo step: per line the number of closed
periods, MAPE (`AVERAGEIFS` of APE) and mean error; per line and closed period: Forecast (lead 1) and
when it was captured, First forecast and when, Actual, Error = Actual − Forecast, APE =
|Error| / |Actual| ("n.m." when the actual is 0), and ▲ Favourable / ▼ Unfavourable from the
variance tool's `inferType` / `profitSign`. Live formulas into the archive.

## Re-forecast drivers

Lines whose first forecast cell is `prev × (1 + rate)` (`=G10*(1+H9)`, `=(1+Growth)*G10`, a name or
another sheet's cell): the trailing n-period actual growth (compound when both ends are positive,
else the mean of the period changes) is proposed for the rate cell, if it is a typed number. The
dialog lists proposals; only ticked ones are applied (one undo step).

Tests: `tests/finance/rolling.test.ts` (12-month model rolled 3 times), e2e `tests/e2e/flows/rolling.spec.ts`, axe scans.
