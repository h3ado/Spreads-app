# Consolidation (`src/finance/consolidation/`)

Finance › Build Model › **Consolidation…** (dialog `ui/ConsolidationDialog.tsx`, a lazy chunk in
the model-builder host). Builds a group consolidation of 2–10 entities as ONE undo step ("Build
consolidation"): plain formulas, no resource (the state is the cells, the defined names and the
`Group` timeline, which already round-trip through collab and .xlsx).

| File | What |
| --- | --- |
| `accounts.ts` | The group chart of accounts (`GROUP_ACCOUNTS`: type, translation rate), `suggestAccount(label)` (auto-map; totals and checks are never mapped). |
| `build.ts` | Sources (`modelSource` for a three-statement model's IS + BS, `sheetSource` for a sheet with an account column), `autoMap`, `suggestPairs`, `consolidationProblem`, `previewConsolidation`, `buildConsolidation`. |

## Sheets

- **Cons workings** — labels in column D on a new timeline (`Group`, the first entity's periods;
  every entity must have the same period ends). Columns A–C of the mapping table hold the entity,
  the group account label and the sign (blue): each entity's local lines are
  `SUMIFS(period column, entity column, entity name, account column, account label)`, so editing a
  mapping row re-maps the line live. Sections: settings (`Cons_Currency`, `Cons_Tolerance`),
  entities (`Cons_<Entity>_Ownership`, `_NCI`), exchange rates (`_Closing`, `_Average` rows,
  `_Historical`), the mapping, each entity in local currency (P&L, assets, liabilities, equity,
  each with its total, and a balance check) and translated, the eliminations, the group, checks.
- **Consolidation** — one period (`Cons_Period`, default the last actual) as columns: each entity
  translated | Eliminations | Group, read with `INDEX(workings row, Cons_Period)`; totals and a
  balance check per column.

## Sign convention and translation

P&L income positive, costs negative; assets, liabilities and equity positive (the three-statement
builder's convention; a line stored the other way gets sign −1). Translation into the presentation
currency (rates = presentation currency per unit of the functional currency):

| Line | Rate |
| --- | --- |
| P&L | the period's average rate |
| assets, liabilities | the period's closing rate |
| share capital, other equity | the historical rate |
| retained earnings | historical in the first period, then previous translated + (movement in local) × average |
| currency translation reserve | translated assets − liabilities − equity (so the translated balance sheet balances) |

With "market rates" the closing rate is `FXRATE(cur, pres, PERIOD.END())` and the average the mean
of `FXRATE` at the period's start and end.

## Eliminations (per period, presentation currency)

- **Intercompany pairs** (`balance`: A's intercompany receivable ↔ B's intercompany payable;
  `trading`: A's intercompany revenue ↔ B's intercompany cost): both sides are eliminated; the
  mismatch (receivable − payable, or revenue + cost) stays on "Unreconciled intercompany balance /
  trading", so the group still balances, and `Cons_IC_Mismatch` (largest absolute mismatch) is
  compared with `Cons_Tolerance`. One pair per entity and side.
- **Investment vs subsidiary equity**: every "Investment in subsidiaries" line is eliminated;
  subsidiaries' share capital and other equity are eliminated; goodwill = investments −
  Σ ownership × (share capital + other equity). Without an investment line this is a negative
  amount (a bargain purchase) — map the parent's investment.
- **Non-controlling interests**: NCI % × each subsidiary's retained earnings and translation
  reserve leave those lines; the NCI line is NCI % × the subsidiary's total equity; the P&L shows
  NCI % × the subsidiary's net income ("of which non-controlling interests").

## Checks

Integrity rule `block-checks` (and spreadsheet tests): `Cons_Check_Balance` (group assets −
liabilities − equity), `Cons_Check_Elims` (balance-sheet and P&L eliminations net to zero),
`Cons_Check_Local` (each entity balances in its own currency), `Cons_IC_Mismatch` ≤ `Cons_Tolerance`
(a warning). Tests: `tests/finance/consolidation.test.ts` (hand-calculated two-entity EUR case),
`tests/e2e/flows/consolidation-schedules.spec.ts`.

Gaps: one parent; acquisitions at inception (no pre-acquisition retained earnings, no step
acquisitions or disposals); one intercompany pair per entity and side; FX on intercompany
balances is not split out of the mismatch; summary sheet shows one period at a time.
