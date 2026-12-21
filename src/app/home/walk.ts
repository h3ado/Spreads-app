/**
 * Lists the workbooks in a folder the browser gave access to (a FileSystemDirectoryHandle), with
 * the same limits as the desktop shell (electron/home.cjs): one level, or with subfolders up to
 * three; at most 2,000 files; about two seconds; hidden folders, packages and node_modules left
 * out. Written against the few members it uses, so tests pass plain objects.
 */
import { extensionOf, LIST_LIMITS, skipFolder } from './model'

export interface WalkFile {
  kind: 'file'
  name: string
  getFile(): Promise<{ lastModified: number; size: number }>
}
export interface WalkDir {
  kind: 'directory'
  name: string
  values(): AsyncIterable<WalkFile | WalkDir>
}

export interface WalkedFile {
  /** Folders from the chosen folder down to the file, then its name. */
  path: string[]
  name: string
  ext: string
  modified: number | null
  size: number | null
  handle: WalkFile
}

export async function walkFolder(root: WalkDir, options: { recursive: boolean; extensions: readonly string[]; now?: () => number; maxFiles?: number; timeLimitMs?: number }): Promise<{ files: WalkedFile[]; truncated: boolean; timedOut: boolean }> {
  const maxDepth = options.recursive ? LIST_LIMITS.maxDepth : 1
  const maxFiles = Math.min(options.maxFiles ?? LIST_LIMITS.maxFiles, LIST_LIMITS.maxFiles)
  const now = options.now ?? Date.now
  const deadline = now() + (options.timeLimitMs ?? LIST_LIMITS.timeLimitMs)
  const extensions = new Set(options.extensions.map((e) => e.replace(/^\./, '').toLowerCase()))
  const files: WalkedFile[] = []
  let truncated = false
  let timedOut = false
  const queue: Array<{ dir: WalkDir; path: string[]; depth: number }> = [{ dir: root, path: [], depth: 1 }]
  outer: while (queue.length) {
    const { dir, path, depth } = queue.shift()!
    const entries: Array<WalkFile | WalkDir> = []
    try {
      for await (const entry of dir.values()) {
        entries.push(entry)
        if (now() > deadline) break
      }
    } catch (error) {
      if (dir === root) throw error
      continue
    }
    entries.sort((a, b) => a.name.localeCompare(b.name))
    for (const entry of entries) {
      if (now() > deadline) {
        timedOut = true
        break outer
      }
      if (entry.name.startsWith('.')) continue
      if (entry.kind === 'directory') {
        if (depth < maxDepth && !skipFolder(entry.name)) queue.push({ dir: entry, path: [...path, entry.name], depth: depth + 1 })
        continue
      }
      const ext = extensionOf(entry.name)
      if (!extensions.has(ext)) continue
      if (files.length >= maxFiles) {
        truncated = true
        break outer
      }
      let modified: number | null = null
      let size: number | null = null
      try {
        const file = await entry.getFile()
        modified = file.lastModified
        size = file.size
      } catch {
        // Listed without details.
      }
      files.push({ path: [...path, entry.name], name: entry.name, ext, modified, size, handle: entry })
    }
  }
  return { files, truncated, timedOut }
}
