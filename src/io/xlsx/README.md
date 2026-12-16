# Excel import and export (`src/io/xlsx/`)

`index.ts` runs the pipeline. **Import:** ExcelJS reads cells, styles and sheet layout
from a trimmed copy of the package (`exceljs-input.ts`; ExcelJS throws on parts it does
not expect), then one step per part reads that part's XML from the package
(`package.ts`, `xml.ts`). **Export:** ExcelJS writes cells, styles and layout, then each
part module patches or adds parts in the package, which is zipped again. Every step can
add lines to the `FileReport` (`report.ts`) that `decodeFile`/`encodeFile` return to
the app.

| Module | Part |
| --- | --- |
| `cells.ts`, `styles.ts`, `richtext.ts`, `layout.ts` | values, formulas, formats, rich text, widths/heights |
| `formulas.ts`, `dynamic-arrays.ts` | `_xlfn.`/`_xlpm.` prefixes, dynamic-array metadata |
| `names.ts` | defined names |
| `conditional-formatting.ts`, `dxf.ts` | conditional formatting and differential formats |
| `validation.ts` | data validation |
| `comments.ts` | notes and threaded comments |
| `hyperlinks.ts` | hyperlinks |
| `tables.ts` | tables (ListObjects) |
| `filters.ts` | AutoFilter and sort state |
| `slicers.ts` | table slicers (x15 `tableSlicerCache`, slicer parts, `sle:slicer` anchors) <-> slicer drawings whose spec has `source: { kind: 'table' }`; the selection is the table's AutoFilter |
| `drawings.ts`, `charts-import.ts`, `charts-export.ts` | pictures, chart anchors, charts and chartEx |
| `shapes.ts` | shapes, text boxes, connectors, groups (read ungrouped), linked (camera) pictures |
| `controls.ts` | form controls: VML shapes (shared with notes), ctrlProps, `<controls>`, a14 drawing shapes |
| `outline.ts` | row/column groups (`<row/col outlineLevel hidden collapsed>`, `sheetFormatPr outlineLevelRow/Col`, `outlinePr summaryBelow/summaryRight`) both ways |
| `sparklines.ts` | `x14:sparklineGroups` both ways: type, colours, markers, axis rules, empty cells, hidden data, right-to-left, date axis (`dateAxis` + the group's `xm:f`) |
| `protection.ts` | sheet/workbook protection |
| `print.ts` | print settings |
| `view.ts`, `theme.ts` | view, theme, calculation settings |
| `pivots.ts` | app pivots over sheet ranges <-> Excel PivotTables (cache definition with worksheet source, `refreshOnLoad`, empty records; calculated fields as `cacheField formula databaseField="0"`, calculated items as `calculatedItems`; list filters as hidden items); data-table and measure pivots stay values |
| `whatif.ts` | data tables (`<f t="dataTable" ref r1 r2 dt2D dtr>`, Excel's {=TABLE()}), scenarios (`<scenarios>`), watch window, things only one side has |
| `solver.ts` | Solver models <-> Excel's hidden `solver_*` names |
| `risk.ts` | Monte Carlo set-up and RISK.* formulas <-> custom XML part `urn:spreadsheet-app:risk` (Excel sees the mean values) |
| `linked.ts` | linked data types (Stocks, Geography): cells exported as text, dot syntax `A2.Price` <-> Excel's `_FV(A2,"Price")` |
| `extras.ts` | the resources that keep Excel settings Univer has no model for |
| `app-parts.ts`, `app-data.ts` | app-only data in custom XML parts `urn:spreadsheet-app:{plugins,schedules,alerts,branches,timelines,audit-trail}` (one part per feature; Excel keeps and ignores them). Scripts, notebooks, tests, connections, queries and risk have their own modules with the same layout |

`../legacy.ts` reads .xls/.ods/.xlsb with SheetJS and hands an in-memory .xlsx to this
importer; `../crypto.ts` decrypts password-protected packages (Agile and Standard).
`../encrypt.ts` is the inverse for Export › Excel workbook with password…: Agile 4.4
(AES-256-CBC, SHA-512, spinCount 100,000, 4096-byte segments, dataIntegrity HMAC) in an OLE
compound file written by `../cfb.ts` with the `\x06DataSpaces` storage Excel writes
(`encodeFile(..., { password })`).

## Where each part lives in a Univer snapshot

Checked against the installed 1.6.3 type definitions and real `workbook.save()` output.
Ranges are `{ startRow, endRow, startColumn, endColumn, rangeType? }`, zero-based.

- **Defined names** — resource `SHEET_DEFINED_NAME_PLUGIN`:
  `{ [id]: { id, name, formulaOrRefString, localSheetId, hidden?, comment? } }`.
  A plain reference is stored without `=` (`Model!$B$2:$B$7`), anything else with it
  (`=SUM(...)`, `=LAMBDA(...)`). `localSheetId` is a sheet id or `'AllDefaultWorkbook'`.
- **Conditional formatting** — `SHEET_CONDITIONAL_FORMATTING_PLUGIN`:
  `{ [sheetId]: [{ cfId, ranges, stopIfTrue, rule }] }`, first rule = highest priority.
  `rule.type` is `highlightCell` (with `subType` number/text/timePeriod/rank/average/
  uniqueValues/duplicateValues/formula, `operator`, `value`, `style`), `colorScale`
  (`config: [{ index, color, value: { type, value } }]`), `dataBar` (`config: { min, max,
  isGradient, positiveColor, nativeColor }`, `isShowValue`) or `iconSet` (`config:
  [{ operator, value, iconType, iconId }]` best icon first, `isShowValue`). Value types:
  `num | min | max | percent | percentile | formula` (formula values start with `=`).
  Icon ids index Univer's list for the set, which is best-first except 4Rating/5Rating.
- **Data validation** — `SHEET_DATA_VALIDATION_PLUGIN`: `{ [sheetId]: [{ uid, type,
  ranges, formula1, formula2, operator, allowBlank, showDropDown, showErrorMessage, error,
  errorStyle (0 info, 1 stop, 2 warning), errorTitle, showInputMessage, prompt,
  promptTitle }] }`. Literal lists are JSON arrays in `formula1` (`["a","b"]`; comma
  lists are read too); range/name sources are formulas. Types: list, listMultiple,
  whole, decimal, date, textLength, custom, checkbox, any (no time validator).
- **Notes** — `SHEET_NOTE_PLUGIN`: `{ [sheetId]: { [row]: { [col]: { id, row, col,
  width, height, note, show } } } }`.
- **Thread comments** — `SHEET_UNIVER_THREAD_COMMENT_PLUGIN`: `{ [sheetId]: [{ id,
  threadId, ref ('B1'), dT ('2026/11/02 09:15'), personId, authorName?, text:
  IDocumentBody, attachments, resolved?, children: [replies with parentId and the same
  threadId] }] }`. `unitId`/`subUnitId` are overwritten on load.
- **Hyperlinks** — no resource: a custom range in the cell's rich text,
  `cell.p.body.customRanges = [{ startIndex, endIndex, rangeId, rangeType: 0,
  properties: { url } }]`. Internal targets: `#gid=<sheetId>&range=A1`,
  `#rangeid=<definedNameId>`.
- **Filters** — `SHEET_FILTER_PLUGIN`: `{ [sheetId]: { ref, filterColumns: [{ colId
  (sheet column), filters?: { blank?, filters }, customFilters?: { and?, customFilters:
  [{ val, operator? }] }, colorFilters? }], cachedFilteredOut: [rows] } }`.
- **Tables** — `SHEET_TABLE_PLUGIN`: `{ [sheetId]: { tables: [{ id, name, range (header
  + data, no totals row), options: { showHeader, showFooter, showAutoFilter,
  tableStyleId: 'table-default-N' }, filters: { tableColumnFilterList }, columns: [{ id,
  displayName, dataType, formula, totalsRowFunction?, totalsRowLabel?, meta, style }],
  meta }], tableFilteredOutRows } }` (plus `SHEET_RANGE_THEME_MODEL_PLUGIN` for themes).
- **Drawings (pictures, charts, slicers)** — `SHEET_DRAWING_PLUGIN`: `{ [sheetId]: {
  data: { [drawingId]: drawing }, order } }`. Common: `transform { left, top, width,
  height, angle, flipX, flipY }` in pixels including the 46 px row header and 20 px
  column header, `axisAlignSheetTransform { from, to: { row, rowOffset, column,
  columnOffset } }` (pixels), `anchorType` '0' move / '1' move+size / '2' absolute.
  Pictures: `drawingType: 0, imageSourceType: 'URL', source: 'data:image/png;base64,...'`.
  Charts: `drawingType: 8, componentKey: 'sheet-chart', data: { spec: ChartSpec }`.
  Slicers: `componentKey: 'sheet-data-slicer'`.
  Shapes, text boxes, form controls and linked pictures: `drawingType: 8, componentKey:
  'sheet-object', data: { object: ObjectSpec }` (src/objects/model.ts); rotation is
  `transform.angle`.
- **Sheet protection** — `SHEET_WORKSHEET_PROTECTION_PLUGIN` keyed by *unit id*:
  `{ [unitId]: [{ permissionId, unitType: 2, unitId, subUnitId, viewState, editState }] }`;
  `SHEET_RANGE_PROTECTION_PLUGIN`: `{ [sheetId]: [{ ranges, permissionId, id, unitType:
  3, subUnitId, viewState, editState }] }`; `SHEET_WORKSHEET_PROTECTION_POINT_PLUGIN`.
  Because the worksheet resource is keyed by the unit id (only known after load),
  imports do not create Univer protection.
- **Sheet fields** — `zoomRatio`, `rowHeader.hidden`, `columnHeader.hidden`,
  `rightToLeft`, `showGridlines`, `defaultColumnWidth`, `defaultRowHeight`, `freeze`,
  `tabColor`, `hidden`. Workbook: `calculationSettings { iterativeCalculation,
  maxIterations, maxChange }`. There is no active-sheet or selection field.

App feature resources (read through their own modules' types):

- `SHEET_DATA_TOOLS_PLUGIN` (src/tools/shared/state.ts): `{ sheets: { [sheetId]: {
  outline: { rows, columns: { levels: [[start, end, level]], collapsed: [[level, start]],
  hidden: [[start, end, 1]], summaryAfter } }, filterHidden?, pageBreaks? } },
  customLists }`.
- `SHEET_PLUGINS_PLUGIN` (src/plugins/state.ts): `{ version: 1, plugins: [{ manifest, enabled }] }`;
  in .xlsx the part `urn:spreadsheet-app:plugins`, re-validated on import.
- `SHEET_SCHEDULES_PLUGIN` / `SHEET_ALERTS_PLUGIN` (src/util/keyed-resource.ts): `{ version: 1,
  items: { [key]: item } }`; in .xlsx alert cell targets carry `sheet` (a name) instead of
  `sheetId`, and `pivot:<id>` schedules carry `pivot: { sheet, row, column }` (the pivot's
  anchor), mapped back to the re-imported pivot's new id.
- `SHEET_FIN_SCENARIOS_PLUGIN` (src/finance/scenarios/model.ts, keyed like schedules): `{ version: 1,
  items: { [id]: set | tornado } }`; a set is `{ kind: 'set', name, inputs: [{ name }], scenarios:
  [{ id, name }], values: { [input]: { [scenarioId]: value } }, active, block, linked: { [input]:
  { original: { v, f } } }, outputs }`, a tornado `{ kind: 'tornado', output, outputLabel, inputs,
  at, rows, chartId, computedAt }` (cells by `sheetId`). In .xlsx (scenarios.ts): the part
  `urn:spreadsheet-app:scenarios` (tornado cells carry the sheet's name), plus one Excel
  `<scenario>` per scenario on the block's sheet whose changing cell is the `Scenario_Active`
  selector (comment marks them; not re-imported into Scenario Manager). The block itself is
  plain cells, INDEX/MATCH formulas, a list validation and defined names.
- `SHEET_BRANCHES_PLUGIN` (src/branches/model.ts): the branch list only; snapshots stay in
  .sheet files and Version History.
- `SHEET_AUDIT_TRAIL_PLUGIN` (src/audit-trail/model.ts): `{ settings, signoffs: { [id]: { at,
  label, reviewer, role, note, sha256, contentSha, size, versionId, docName, prev? } }, edits:
  { [id]: { at, sheetId, sheetName, who, cells: [{ row, col, a1, old, new, newFormula? }],
  reason?, undone? } }, counts, archive }`; in .xlsx the part `urn:spreadsheet-app:audit-trail`
  names sheets by name. Signed snapshots stay in Version History only.
- `SHEET_WHATIF_PLUGIN` (src/whatif/state.ts): `{ version: 1, tables: { [sheetId]: [{
  id, range, rowInput?, columnInput? }] }, scenarios: { [sheetId]: [{ id, name, cells:
  [{ row, column, value }], comment, createdAt, modifiedAt }] } }`.
- `SHEET_AUDIT_PLUGIN` (src/audit/store.ts): `{ watches: [{ sheetId, row, column }],
  ignored, checking, rules, calculation: 'auto' | 'manual' }`.
- `SHEET_SOLVER_PLUGIN` (src/analysis/store.ts): `{ version: 1, models: { [sheetId]:
  SolverModel } }` (src/analysis/solver/model.ts); in .xlsx the hidden sheet-level
  `solver_*` names Excel's Solver add-in uses (`solver.ts`).
- `SHEET_RISK_PLUGIN` (src/risk/store.ts): `RiskModel` (src/risk/model.ts); in .xlsx a
  custom XML part (`risk.ts`) with the model (cells carry `sheetName`) and every RISK.*
  cell's formula and exported value, restored on import when the cell is unchanged.
- `SHEET_DATA_PLUGIN` (src/data/db/persist.ts): `{ version: 3, tables, pivots, model, dataSheets }`;
  pivots write their results into ordinary cells; range pivots are also written as Excel
  PivotTables (`pivots.ts`).

Resources this folder reads and writes:

- `SHEET_PRINT_SETTINGS_PLUGIN`: `{ version: 1, sheets: { [sheetId]: PrintSettings } }`
  (see `print.ts`). Registered and edited (undoable mutation) by the Print feature in
  `src/print/store.ts`; keep the shape stable, files store it.
- `SHEET_XLSX_EXTRAS_PLUGIN` (registered by `../print-settings.ts`): `{ version: 1, sheets: { [sheetId]: SheetExtras },
  workbook: WorkbookExtras }` (see `extras.ts`): kept filter criteria and sort state,
  protection attributes with hashes, unlocked ranges, view details, theme part, calcPr,
  R1C1, active sheet, default font.
