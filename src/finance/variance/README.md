# Variance analysis (`src/finance/variance/`)

Finance › Analysis › **Variance Analysis…** compares Actual with Budget (and optionally a
Forecast or the Prior year), line by line, as live formulas, with a variance bridge chart.
**Draft Commentary with AI** proposes one-line comments for the largest variances.

| File | What |
| --- | --- |
| `model.ts` | Pure: label matching (`matchLabels`, `normaliseLabel`), line types (`inferType`), cost storage (`detectCostStorage`), `favourability`, `variancePercent`, `flagged`, `periodValue`, bridge maths (`rankDrivers`, `bridgeSteps`), the blue/orange palette. |
| `plan.ts` | Pure: the block's cells, names, drop-downs, conditional formats and the bridge's helper table (`planVariance`). |
| `build.ts` | `resolveVariance` (reads sources, matches, infers), `previewVariance` (dialog), `buildVariance(api, options)` (ONE undo step "Build variance analysis"), `bridgeChartSpec`. |
| `commentary.ts` | `varianceBlocks` (found by their defined names), `commentaryPayload`, `framePayload` (untrusted `<variance_payload>`). |
| `index.ts` | `installVariance` (from `installFinance`): commands `finance.variance.open` / `finance.variance.commentary`, ribbon group, `window.__variance` in dev. |
| `ui/VarianceDialog.tsx` | The dialog (inside the model-builder host, `msb-` CSS). |

## Sources and matching

`lines` is one column of labels. Each source's `values` is one column (its labels: `labels`, else
the line-items column when on the same sheet, else the nearest text column to the left), a
two-column range (labels, numbers), or rows across a timeline's period columns. `lookup: true`
(pivot outputs, whose rows move on refresh) writes `IFERROR(INDEX(values, MATCH("label", labels,
0)), 0)` instead of a cell reference. Matching: the user's `mapping` (line → source label or
null), then exact trimmed text, then normalised (case, spacing, punctuation, `&` = and); repeated
labels pair in order. Unmatched lines and unused source labels are reported (`preview.unmatched`,
`match.unused`); the dialog's review table changes them.

## The block

```
Title · sources note
Highlight when |Var %| is at least      [10%]      <P>_ThresholdPct   (0 = off)
…or when |Var| is at least              [0]        <P>_ThresholdAbs
Costs are stored as                     [Positive] <P>_CostsAs        (drop-down; detected)
Period (1–N)                            [6]        <P>_Period         (timeline sources only)

Line | Type | Actual | Budget | Var | Var % | (F | Var vs F | %) | Favourable? | Flag | Commentary
```

- Values: `=Sheet!$B$5`, or for timeline rows `SUMIFS(row, TL_X_Index, P_Period)` (single),
  `SUMIFS(row, TL_X_Index, "<="&P_Period, TL_X_FY, INDEX(TL_X_FY, P_Period))` (year to date),
  `SUMIFS(row, TL_X_FY, INDEX(TL_X_FY, P_Period))` (full fiscal year).
- `Var = Actual − Budget`, `Var % = IF(Budget=0, "n.m.", Var/ABS(Budget))`; the same against
  the third source.
- Type (drop-down Revenue / Cost / Profit / Other): costs by `isExpenseLabel` (the integrity
  checks' reading), revenue by keywords, profits and subtotals by `isProfitLabel`. The profit
  sign `IF(Type="Cost", IF(P_CostsAs="Negative", 1, −1), IF(Type="Other", 0, 1))` × Var > 0 →
  "▲ Favourable", < 0 → "▼ Unfavourable", 0 → "● No variance", Other → "–". Costs stored
  negative are detected like the sign-convention rule (¾ of the numbers negative).
- Flag: "◆ Review" when |Var %| ≥ P_ThresholdPct or |Var| ≥ P_ThresholdAbs (each 0 = off).
- Conditional formats: Favourable? blue (#DCEBF7 / #0B4F8A) or orange (#FCE7CC / #7A4100) by its
  marker, Var and Var % text in the same colours, flagged labels bold on grey. The ▲ ▼ ◆ text
  carries the meaning without colour.
- Names: `<P>_Lines`, `_Type`, `_Actual`, `_Budget`, `_Var`, `_VarPct`, `_Forecast`/`_PriorYear`,
  `_VarF`/`_VarPY`, `_Favourable`, `_Flag`, `_Commentary`, `_Bridge`, `_BudgetTotal`, `_ActualTotal`
  (`P` = `Variance`, `Variance2`…).

## Bridge

A helper table beside the block (one blank column): per driver (revenue and cost lines that are not
totals) its budget and actual effect on profit (profit sign × value), Effect, Size = |Effect| and
Rank (`SUMPRODUCT(--(sizes>size)) + SUMPRODUCT(--(sizes above = size))`, so ties rank in order).
Under it the chart's table: `Budget: <total>` (the last profit line, or the sum of the drivers'
effects), the top N by rank (`INDEX/MATCH` on the rank), `Other` = (end − start) − Σ top N, and
`Actual: <total>`, so the bars always tie; a check row (= 0). The chart is a live waterfall
drawing (`src/charts`) over that table with `options.waterfallSteps` (Favourable `#0072B2`,
Unfavourable `#E69F00`, Total grey), totals first and last, data labels on. Order and membership
follow the numbers live.

## Commentary

`finance.variance.commentary` finds the block under the active cell (else the last one), takes up to
8 non-profit lines with the largest |Var| and sends them, framed as untrusted data, to the
assistant's guided action `variance-commentary` (`src/ai/actions`, tools `read_range` and
`write_range` only). Claude's comments arrive as `write_range` proposals into the Commentary cells,
applied only when approved (one undo step). Stand-in: `server/fake-variance.mjs` (AI_FAKE=1).

## Tests

`tests/finance/variance.test.ts` (pure rules, the real engine: formulas, negative costs, mapping,
timeline periods, bridge ties, chart spec, integrity clean, undo, commentary payload and the
stand-in), e2e `tests/e2e/flows/variance.spec.ts`, axe scans in `axe.spec.ts`, a phone test.

Gaps: blocks don't re-match when source labels change (formulas follow cells, not labels, except
lookups); no .xlsx-specific handling beyond ordinary cells, names, validation, formats and the chart;
the bridge drivers are fixed when built (a Type changed to Profit later still counts as a driver).
