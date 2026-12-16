# Recognise Model Structure (`src/finance/recognise/`)

Finance › Model › Model ▾ › Recognise Model Structure… infers the structure of a model built
elsewhere (opened from .xlsx) so the Phase 6 tools work on it. Nothing in the model's own cells is
rewritten unless the user ticks "Apply input colouring".

| File | What |
| --- | --- |
| `detect.ts` | Pure detector over the integrity view + font colours: timelines, inputs per sheet, colour convention and its breaks, statement blocks with subtotals, key lines, outputs, scalar inputs. Every finding has a confidence and reasons. |
| `plan.ts` | Pure: the `MDL_` names, the "Model Map" report cells, the colouring cells. |
| `apply.ts` | Reads the live workbook (`readRecogniseView`) and applies a reviewed choice as ONE undo step ("Recognise model structure"). No UI. |
| `ui/RecogniseDialog.tsx` | Review dialog (lazy chunk): untick or correct header row, period columns, dates, block ranges and kinds. |
| `index.ts` | Eager and tiny: the command `finance.recognise-model` and the `finance.menu.model` dropdown. `window.__recognise.controller()` in dev/`?perf` builds. |

## Detection

- **Timelines**: per sheet, the longest run (≥ 3) of neighbouring header cells that follow on period
  by period: `2019A`/`2025E`/`FY26F`, `FY2025`, year numbers, `Q1 2025`, `H1 FY26`, `Jan-25`, or
  date cells (month ends = period ends, 1st = starts). A/F from the suffixes, else a flag row
  (`A`/`F`/`E`/`Actual`/`Forecast`) within two rows. Fiscal year end from yearly dates or a stated
  "fiscal year ends 30 June" / "FYE June" in the top rows, else December. Sheets that already have a
  timeline are skipped. A header starting in column A cannot be adopted (no label column).
- **Inputs**: constants formulas read (`src/audit-trail/inputs.ts` `buildInputIndex`/`listInputs`),
  numbers only, header and flag rows left out. Colour convention = at least half of the inputs blue;
  only then are breaks listed (input not blue, formula blue, link not green when links are mostly green).
- **Blocks**: segments start at statement titles and header rows; a segment is an income statement,
  balance sheet, cash flow or valuation block when at least three of its labels (a title counts
  three) match that kind. Subtotals: rows whose formulas are mostly `SUM` over the rows right above.
- **Names** (`MDL_` prefix, comment `NAME_COMMENT`): blocks (`MDL_IS`, `MDL_BS`, `MDL_CF`,
  `MDL_Valuation`), key lines over the period columns (`MDL_Revenue`, `MDL_EBITDA`,
  `MDL_TotalAssets`, `MDL_TotalLiabEquity`, `MDL_Cash`, `MDL_EndingCash`, …), outputs (`MDL_NPV`,
  `MDL_IRR`, `MDL_EV`, `MDL_EquityValue`, `MDL_ValuePerShare`) and single-cell inputs
  (`MDL_WACC`, `MDL_Tax_rate`, …; scenarios pick inputs by name). A later run replaces or removes
  its own names and never touches names with other comments.

## Applying

Timelines are inserted with `adopted: true` (`src/finance/timeline/model.ts`): the anchor is the
model's header row, nothing is written, and `firstFreeRow` is the next row, so the integrity checks
(forecast hard-codes, balance check, cash tie), the linter, `PERIOD.*` and the rolling forecast see
the model's own columns. Undo removes timelines, names, colours and the Model Map sheet together.

Gaps: one timeline per sheet; non-contiguous period columns (a gap or a total column inside the
run) end the run; a quarter or half header is read on the stated (or December) fiscal year;
adopted timelines get no `TL_` names, so tools that use `TL_<name>_…` (variance by timeline row)
do not see them.
