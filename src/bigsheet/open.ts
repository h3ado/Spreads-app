/**
 * Opening a data file (File › Open, a dropped or launched file): CSV/TSV/Parquet
 * with more rows than the data sheet threshold (default 200,000; see model.ts)
 * becomes a data sheet instead of being put into cells, which Univer keeps in
 * memory one object per cell.
 */
import { dataSheetThreshold } from './model'
import { loadBigsheet } from './index'
import { loadDataController } from '../data'

const TEXT = /\.(csv|tsv|tab|txt)$/i
const PARQUET = /\.(parquet|pq)$/i

/** Rows of a text file, counted up to `limit + 2` (enough to decide). */
function countLines(bytes: Uint8Array, limit: number): number {
  let lines = 0
  for (let i = 0; i < bytes.length; i++) {
    if (bytes[i] === 10 && ++lines > limit + 1) return lines
  }
  return bytes.length && bytes[bytes.length - 1] !== 10 ? lines + 1 : lines
}

/** Whether a file should open as a data sheet, and how many data rows it has (at least). */
export async function dataSheetCandidate(name: string, bytes: Uint8Array, threshold = dataSheetThreshold()): Promise<{ open: boolean; rows: number }> {
  if (TEXT.test(name)) {
    const rows = Math.max(0, countLines(bytes, threshold) - 1)
    return { open: rows > threshold, rows }
  }
  if (PARQUET.test(name)) {
    const controller = await loadDataController()
    const { total } = await controller.readParquet(bytes, 0)
    return { open: total > threshold, rows: total }
  }
  return { open: false, rows: 0 }
}

/** Imports the bytes into the database of the active workbook and shows them as a data sheet. */
export async function openBytesAsDataSheet(name: string, bytes: Uint8Array): Promise<string | null> {
  const controller = await loadBigsheet()
  const format = /\.(tsv|tab)$/i.test(name) ? 'text/tab-separated-values' : PARQUET.test(name) ? 'application/vnd.apache.parquet' : 'text/csv'
  return controller.openFile(new File([bytes as unknown as BlobPart], name.replace(/\.txt$/i, '.csv'), { type: format }))
}
