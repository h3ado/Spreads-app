/**
 * Cell history for workbooks that are not shared: what the cell held in each
 * version Version History saved (src/workbook/versions), wherever that differs
 * from the next newer state. No authors (a local workbook has one).
 *
 * The cell is followed through inserted and deleted rows and columns: between
 * each pair of neighbouring versions the sheet is aligned by content (the
 * aligned diff in src/workbook/diff.ts), which says which older row and column
 * the cell came from. When the cell's row or column did not exist in an older
 * version the walk stops there.
 */
import { cellContent, type CellContent, diffWorkbooks, displayContent, type Snapshot, type SnapshotSheet } from '../workbook/diff'

export interface LocalVersion {
  id: string
  savedAt: number
  kind: string
  name?: string
  snapshot: Snapshot
}

export interface LocalCellEntry {
  versionId: string
  time: number
  versionKind: string
  /** What the cell held in that version. */
  content: CellContent | null
  /** What it held in the next newer state (the following version, or now). */
  newer: CellContent | null
  text: string
  newerText: string
  /** The cell's address in that version. */
  row: number
  col: number
}

export interface LocalCellHistory {
  entries: LocalCellEntry[]
  /** Versions looked at. */
  versions: number
  /** Set when the walk stopped because the row/column (or sheet) did not exist further back. */
  stoppedAt?: { time: number; reason: 'row' | 'column' | 'sheet' }
}

function sheetIn(snapshot: Snapshot, sheetId: string, name?: string): { id: string; sheet: SnapshotSheet } | null {
  const byId = snapshot.sheets?.[sheetId]
  if (byId) return { id: sheetId, sheet: byId }
  if (!name) return null
  for (const [id, sheet] of Object.entries(snapshot.sheets ?? {})) if (sheet?.name === name) return { id, sheet }
  return null
}

const one = (snapshot: Snapshot, id: string, sheet: SnapshotSheet): Snapshot => ({ sheetOrder: [id], sheets: { [id]: { ...sheet, id } }, styles: snapshot.styles })
const same = (a: CellContent | null, b: CellContent | null) => displayContent(a) === displayContent(b) && (a?.formula ?? null) === (b?.formula ?? null)

/**
 * Where `index` of the newer sheet was in the older one, or -1 when it did not
 * exist there. The alignment cannot tell an edited row from a deleted one plus an
 * inserted one, so an unmatched row is placed by the nearest matched row above
 * it; it counts as inserted only when that older row is matched elsewhere.
 */
function mapBack(map: Int32Array | undefined, index: number): number {
  if (!map || !map.length) return index
  if (index < map.length && map[index] >= 0) return map[index]
  let guess = index
  for (let i = Math.min(index, map.length) - 1; i >= 0; i--) {
    if (map[i] >= 0) {
      guess = map[i] + (index - i)
      break
    }
    if (i === 0) guess = index
  }
  if (index < map.length && map.includes(guess)) return -1
  return guess
}

/**
 * @param current the open workbook
 * @param versions saved versions of it, newest first
 */
export function localCellHistory(current: Snapshot, versions: LocalVersion[], sheetId: string, row: number, col: number): LocalCellHistory {
  const start = sheetIn(current, sheetId)
  const entries: LocalCellEntry[] = []
  if (!start) return { entries, versions: 0 }
  const name = start.sheet.name
  let newer = { snapshot: current, sheetId, sheet: start.sheet, row, col }
  let newerContent = cellContent(start.sheet.cellData?.[row]?.[col])
  let looked = 0
  for (const version of versions) {
    looked++
    const found = sheetIn(version.snapshot, newer.sheetId, name)
    if (!found) return { entries, versions: looked, stoppedAt: { time: version.savedAt, reason: 'sheet' } }
    const diff = diffWorkbooks(one(version.snapshot, found.id, found.sheet), one(newer.snapshot, found.id, newer.sheet), { align: true, maxChanges: 1 })
    const sheetDiff = diff.sheets.find((s) => s.sheetId === found.id) ?? diff.sheets[0]
    const oldRow = mapBack(sheetDiff?.rowMap, newer.row)
    const oldCol = mapBack(sheetDiff?.columnMap, newer.col)
    if (oldRow < 0 || oldCol < 0) return { entries, versions: looked, stoppedAt: { time: version.savedAt, reason: oldRow < 0 ? 'row' : 'column' } }
    const content = cellContent(found.sheet.cellData?.[oldRow]?.[oldCol])
    if (!same(content, newerContent)) {
      entries.push({
        versionId: version.id,
        time: version.savedAt,
        versionKind: version.kind,
        content,
        newer: newerContent,
        text: displayContent(content),
        newerText: displayContent(newerContent),
        row: oldRow,
        col: oldCol,
      })
    }
    newer = { snapshot: version.snapshot, sheetId: found.id, sheet: found.sheet, row: oldRow, col: oldCol }
    newerContent = content
  }
  return { entries, versions: looked }
}
