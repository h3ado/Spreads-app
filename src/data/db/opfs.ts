/**
 * Table data that is too large to embed in a workbook file is kept in the browser's
 * origin-private file system (OPFS), one Parquet file per table id. It survives
 * reloads and belongs to this origin only; it does not travel with the `.sheet` file.
 */
const DIRECTORY = 'data-tables'

async function directory(create: boolean): Promise<FileSystemDirectoryHandle | null> {
  if (typeof navigator === 'undefined' || !navigator.storage?.getDirectory) return null
  try {
    const root = await navigator.storage.getDirectory()
    return await root.getDirectoryHandle(DIRECTORY, { create })
  } catch {
    return null
  }
}

const fileName = (tableId: string) => `${tableId.replace(/[^A-Za-z0-9_-]/g, '_')}.parquet`

export function opfsAvailable(): boolean {
  return typeof navigator !== 'undefined' && typeof navigator.storage?.getDirectory === 'function'
}

export async function writeOpfs(tableId: string, bytes: Uint8Array): Promise<boolean> {
  const dir = await directory(true)
  if (!dir) return false
  try {
    const handle = await dir.getFileHandle(fileName(tableId), { create: true })
    const writable = await handle.createWritable()
    await writable.write(bytes as unknown as BufferSource)
    await writable.close()
    return true
  } catch {
    return false
  }
}

/** The stored file, or null when this browser has no data for the table. */
export async function readOpfs(tableId: string): Promise<File | null> {
  const dir = await directory(false)
  if (!dir) return null
  try {
    const file = await (await dir.getFileHandle(fileName(tableId))).getFile()
    return file.size > 0 ? file : null
  } catch {
    return null
  }
}

export async function removeOpfs(tableId: string): Promise<void> {
  const dir = await directory(false)
  try {
    await dir?.removeEntry(fileName(tableId))
  } catch {
    // Already gone.
  }
}

export async function listOpfs(): Promise<Array<{ tableId: string; bytes: number }>> {
  const dir = await directory(false)
  if (!dir) return []
  const out: Array<{ tableId: string; bytes: number }> = []
  const entries = (dir as unknown as { entries(): AsyncIterable<[string, FileSystemHandle]> }).entries()
  for await (const [name, handle] of entries) {
    if (handle.kind !== 'file' || !name.endsWith('.parquet')) continue
    const file = await (handle as FileSystemFileHandle).getFile()
    out.push({ tableId: name.slice(0, -'.parquet'.length), bytes: file.size })
  }
  return out
}
