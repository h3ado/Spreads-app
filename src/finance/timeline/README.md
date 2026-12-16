# Timelines (`src/finance/timeline/`)

The time-period engine for financial models: a workbook defines one or more timelines (period
columns on a fiscal calendar); a header block is written at the timeline's anchor; formulas below
read the period of their own column.

## Files

| File | What |
| --- | --- |
| `model.ts` | `Timeline` type, `readTimeline` (validation), column ↔ period helpers, `timelineForCell` (default timeline). Pure, both threads. |
| `periods.ts` | Period maths on whole days (`computePeriods`, `fiscalYearOf`, `fiscalQuarterOf`, `addMonths`, `periodIndexAt`, `equivalentCount`). Pure, both threads. |
| `header.ts` | The header block cells and the `TL_<name>_…` defined names. Pure. |
| `functions.ts` | `PERIOD.START/END/DAYS/INDEX/FLAG/AT`, `FY`, `FQ`; the worker copy (`setTimelines`, `TIMELINE_CACHE_MESSAGE`). Registered in `src/functions/index.ts`. |
| `service.ts` | `TimelineService`: the `SHEET_TIMELINE_PLUGIN` store, insert / update / remove as ONE undo step each, anchors following structure changes. No UI imports (headless tests). |
| `api.ts` | The API below. |
| `index.ts` | `installTimeline` (called from `src/univer/setup.ts`): service, worker sync + recalculation, ribbon (Finance › Timeline), `window.__timeline` in dev. |
| `ui/host.tsx` | Insert Timeline / Edit Timeline dialog (lazy chunk). |

## Model

```ts
interface Timeline {
  id: string
  name: string                 // [A-Za-z][A-Za-z0-9_]{0,30}; unique per workbook (case-insensitive)
  sheetId: string
  anchor: { row; column }      // top-left of the header block; row labels in this column
  firstPeriodStart: string     // 'YYYY-MM-DD'
  periodicity: 'month' | 'quarter' | 'half' | 'year'
  count: number                // 1..600
  fiscalYearEndMonth: number   // 1..12 (6 = June year end)
  stubStart?: string           // first period starts later (inside it)
  stubEnd?: string             // last period ends earlier (inside it)
  actualsThrough?: string      // periods ending on/before it are Actuals
  columnsPerPeriod: 1
  adopted?: true               // over a header the workbook already had (Recognise Model Structure)
}
```

An **adopted** timeline (`src/finance/recognise`) is registered over an existing header row: the
anchor is that row (the column left of the first period), no header block or `TL_` names are
written, edited or cleared, and `firstFreeRow` is the next row (`headerHeightOf`).

Stored in `SHEET_TIMELINE_PLUGIN` as `{ version: 1, items: { [id]: Timeline } }`, changed only
by `timeline.mutation.set` (`{ unitId, id, value | null }`, keyed `timeline.` in collaboration).
In `.xlsx` it travels in the custom XML part `urn:spreadsheet-app:timelines` (sheet named by
name); the header block is plain cells and the names are ordinary defined names, so Excel shows
both.

## Period rules

- Period *i* starts `i × months` after `firstPeriodStart` on the same day of the month (clamped to
  the month's last day, measured from the first start so it never drifts) and ends the day before
  the next one starts. Days = end − start + 1.
- Stubs move the first period's start / last period's end; such periods have `stub: true`.
- Fiscal year = the calendar year the fiscal year ends in (FYE June: 2025-03-31 → FY2025).
  Fiscal Q1 = the three months after the year end. A period's FY/FQ and calendar
  year/quarter/month are those of its **end** day.
- Actual ⇔ the period ends on or before `actualsThrough`.
- First of FY ⇔ the day before the start is in another FY; last of FY ⇔ the day after the end is.
- Whole days from 1970-01-01; Excel serial = days + 25,569. No clock, no time zone, no DST.

## Header block

Rows at the anchor: `Period #`, `Start`, `End`, `Days`, `Fiscal year` (number, format `"FY"0`),
`Fiscal quarter` (`"Q"0`), `A/F` (text). Actual columns are shaded. Names (workbook scope,
absolute): `TL_<name>_Index`, `_Start`, `_End`, `_Days`, `_FY`, `_FQ`, `_AF`, each one header row
over the period columns.

## Functions

`PERIOD.START([timeline],[offset])`, `PERIOD.END`, `PERIOD.DAYS`, `PERIOD.INDEX`,
`PERIOD.FLAG(type,[timeline])` (`"actual"`, `"forecast"`, `"first_of_fy"`, `"last_of_fy"`,
`"stub"`), `FY([timeline])`, `FQ([timeline])`, `PERIOD.AT(date,[timeline])`.

They use the calling cell's column (`BaseFunction.column`): the same formula filled right gives
each period's value. Timeline argument = name; omitted, the timeline on the cell's sheet whose
columns contain it (the nearest header above when several do), else the workbook's only
timeline. Outside the columns, or offset past either end: `#N/A`; unknown name: `#REF!`; bad
flag type: `#VALUE!`. The formula worker holds a copy posted by `installTimeline` on every store
change, followed by a full recalculation.

## Editing

`service.update(unitId, id, changes, { shiftColumns })` regenerates the block in place as one undo
step (`beginUndoRedoGroup`, append mode). When the count changes and `shiftColumns` is true, whole
columns are inserted after (or deleted from) the right end of the block with Univer's own
commands, so formulas and our stored references to the right move with it; otherwise the header
cells beside the block are written over (or cleared). Anchors follow inserted/deleted/moved rows
and columns (`src/refs/follow.ts`); deleting the anchor cell or its sheet deletes the timeline in
the same undo step. Columns inserted inside the block are not absorbed (edit the timeline instead).

## Lint rule `forecast-break`

`src/lint/engine.ts`: in a row below a timeline's header, inside its forecast columns, the edited
formula is flagged when at least two of the row's other forecast cells share one relative (R1C1)
shape, they are a strict majority of the non-empty forecast cells, and the edited formula has a
different shape. A formula that is only a number is called a typed number. Fix: the row's formula
moved to this column. Customise › Formulas toggles it like the other rules. Without a timeline the
linter takes the forecast columns from the period header above ("2026E", "FY27F", "Forecast";
`src/finance/integrity/light.ts`). Plain typed numbers (not formulas) in forecast columns are the
integrity check `forecast-hardcode` (`src/finance/integrity/`, Finance › Model Check).

## API for builders (`api.ts`)

```ts
import { getTimeline, insertTimeline, updateTimeline, listTimelines, timelineAt } from '../timeline/api'

const t = getTimeline(unitId, 'Main')           // or getTimeline(unitId) for the only one; null if none
t.periods[i]      // { index, start, end, days, fiscalYear, fiscalQuarter, calendar…, actual, firstOfFiscalYear, lastOfFiscalYear, stub }
t.columns[i]      // sheet column of period i
t.letter(i)       // 'C'
t.firstColumn, t.lastColumn, t.firstFreeRow      // lay rows out from firstFreeRow down
t.forecastColumns, t.actualColumns
t.periodAt(column)                               // period index or null
t.name('Days')                                   // 'TL_Main_Days'
t.dates(i)                                       // { start: 'YYYY-MM-DD', end }

await insertTimeline(unitId, { name, sheetId, anchor, firstPeriodStart, periodicity, count, fiscalYearEndMonth, actualsThrough? })
await updateTimeline(unitId, 'Main', { count: 12 }, { shiftColumns: true })
```

A builder typically writes one row of formulas per line item across `t.columns`, using
`=PERIOD.DAYS()`, `=PERIOD.FLAG("forecast")` or `INDEX(TL_Main_…)` so the model re-flows when the
timeline is edited.
