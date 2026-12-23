/**
 * Review › Workbook Statistics: counts for the sheet in view and for the workbook, read from the
 * workbook snapshot (cells, formulas) and from what the features report (tables, charts, comments). Pure.
 */
export interface SheetCells {
  name: string
  /** Sparse cell matrix, as in a Univer snapshot: row → column → cell. */
  cellData?: Record<number, Record<number, { v?: unknown; f?: string | null; si?: string | null } | null | undefined> | undefined> | null
}

export interface SheetCounts {
  name: string
  /** A1 reference of the last cell with data ("A1" for an empty sheet). */
  endOfSheet: string
  cellsWithData: number
  formulas: number
}

const columnName = (index: number): string => {
  let n = index + 1
  let out = ''
  while (n > 0) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

export function countSheet(sheet: SheetCells): SheetCounts {
  let lastRow = -1
  let lastColumn = -1
  let cellsWithData = 0
  let formulas = 0
  for (const [r, row] of Object.entries(sheet.cellData ?? {})) {
    if (!row) continue
    for (const [c, cell] of Object.entries(row)) {
      if (!cell) continue
      const formula = !!cell.f || !!cell.si
      const value = cell.v !== undefined && cell.v !== null && cell.v !== ''
      if (!formula && !value) continue
      cellsWithData++
      if (formula) formulas++
      lastRow = Math.max(lastRow, Number(r))
      lastColumn = Math.max(lastColumn, Number(c))
    }
  }
  return { name: sheet.name, endOfSheet: lastRow < 0 ? 'A1' : `${columnName(lastColumn)}${lastRow + 1}`, cellsWithData, formulas }
}

export interface WorkbookStatistics {
  sheet: SheetCounts & { tables: number; charts: number; comments: number }
  workbook: { sheets: number; cellsWithData: number; formulas: number; tables: number; charts: number; comments: number }
}

export function workbookStatistics(
  sheets: readonly SheetCells[],
  active: number,
  extra: { tables: readonly number[]; charts: readonly number[]; comments: readonly number[] },
): WorkbookStatistics {
  const counts = sheets.map(countSheet)
  const sum = (list: readonly number[]) => list.reduce((a, b) => a + (b || 0), 0)
  const current = counts[active] ?? { name: '', endOfSheet: 'A1', cellsWithData: 0, formulas: 0 }
  return {
    sheet: { ...current, tables: extra.tables[active] ?? 0, charts: extra.charts[active] ?? 0, comments: extra.comments[active] ?? 0 },
    workbook: {
      sheets: sheets.length,
      cellsWithData: sum(counts.map((c) => c.cellsWithData)),
      formulas: sum(counts.map((c) => c.formulas)),
      tables: sum(extra.tables),
      charts: sum(extra.charts),
      comments: sum(extra.comments),
    },
  }
}
