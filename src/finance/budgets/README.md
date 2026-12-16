# Budget collection (`src/finance/budgets/`)

Finance › Planning › **Budget ▾**: budget owners each fill in their own part of the budget. There
is no server round-trip: the user sends the owners their template files and imports what comes back.

| File | What |
| --- | --- |
| `model.ts` | Pure: types, readers (every stored item and every returned file is untrusted), template layout (`planTemplate`), structure (`structureOf`) and hash, `checkSubmission`, protection area maths. |
| `service.ts` | `BudgetService` (headless): set up, sections, `createTemplates`, `check`, `applySubmission`, approve / reject / lock / unlock, the Budget Status sheet. Each change ONE undo step. |
| `steps.ts` | `oneStep` / `OneStep`: mutations pushed into one named undo group (also used by `../rolling`). |
| `store.ts` | The `SHEET_FIN_BUDGETS_PLUGIN` keyed store (eager). |
| `xlsx.ts`, `planning-parts.ts` | `.xlsx` custom XML part `urn:spreadsheet-app:budgets` (sheets by name), hooked from `src/io/xlsx/app-data.ts`. |
| `index.ts` | `installBudgets` (from `installFinance`): commands, ribbon, `window.__budgets` (test hooks). |
| `ui/BudgetDialogs.tsx` | Lazy: Set Up Budget, Owner Templates, Import Submissions, Review Sections (`bud-` CSS). |

## State

`SHEET_FIN_BUDGETS_PLUGIN` = `{ version: 1, items }`, changed only by `finance.budgets.mutation.set`
(`{ unitId, id, value }`; keyed `finance.` in collaboration):

- `budget`: id (random hex), name, status sheet id, `managed` (sheets whose protection locking
  changed, with their previous unlocked areas);
- `section:<id>`: name, owner, sheet, area (input rows × timeline period columns), timeline id,
  optional reference rows and due date, status (`not-sent` → `sent` → `submitted` →
  `approved` | `rejected` → `locked`), approved / locked by whom and when, comment, the last 10
  submissions (file name, time, token, counts, the submitted values);
- `template:<token>`: each issued template's layout, structure hash and locked cells (≤ 400 kept);
- `manifest`: only in a template file (budget id and name, owner, section ids, structure hash,
  token, the "not a security boundary" note).

## Template

One sheet "Budget input": title, instructions, due date, the note that the check is not a security
boundary, then per section its title, the timeline header (7 rows, values), reference rows
(read-only, "Reference: …"), the input rows (blue on cream; formula rows as italic values) and a
Total row (`SUM` of the input rows). Protection (`SHEET_EXCEL_PROTECTION_PLUGIN`, no password):
the sheet is protected with only the input runs unlocked, workbook structure locked. Saved as
`.sheet` and/or `.xlsx` (Excel gets the same protection and keeps the manifest part).

## Checking a returned file

Refused: no manifest, another budget, unknown token, manifest that does not match the issued
template (sections or hash), a section no longer in the budget, a locked section, a missing sheet,
or a changed structure (labels, periods, title, input layout: the hash recomputed from the file's
cells). Reported (and ignored): locked cells that differ from the template (anywhere on the sheet)
and input cells that are not numbers. Nothing from a file is evaluated: a formula counts through
its saved number only. The preview lists every change (section, line, period, old → new).

## Locking

Locking an approved section protects its sheet with everything but the locked sections unlocked
(an already protected sheet keeps its own unlocked areas minus the locked ones; unlocking the last
one restores what the sheet had). If the sign-off audit trail is tracking the workbook, approve,
reject, lock and unlock add an entry to its input log (`audit-trail.mutation.set`, `edit:<id>`,
kind `budget`, the status cell's old → new, the reason); audit entries are not undone with the step.

Tests: `tests/finance/budgets.test.ts`, e2e `tests/e2e/flows/budgets.spec.ts`, axe scans in `axe.spec.ts`.
