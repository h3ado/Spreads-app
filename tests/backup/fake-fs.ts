/**
 * An in-memory stand-in for the File System Access API's FileSystemDirectoryHandle, close
 * enough for src/backup: names checked like the browser does, NotFoundError/TypeMismatchError,
 * writes that only land on close() (the browser's swap file), and permission calls that a test
 * can switch to 'prompt' to act out a lapsed permission.
 */
import type { DirectoryHandleLike, FileHandleLike } from '../../src/backup/folder'

const notFound = (name: string) => new DOMException(`${name} not found`, 'NotFoundError')

function checkName(name: string): void {
  if (!name || name === '.' || name === '..' || /[/\\]/.test(name)) throw new TypeError(`Name is not allowed: ${name}`)
}

export class FakeFile implements FileHandleLike {
  readonly kind = 'file' as const
  data: Uint8Array = new Uint8Array()
  writes = 0
  constructor(readonly name: string, private readonly owner: FakeDir) {}
  async getFile() {
    const data = this.data
    return { size: data.byteLength, arrayBuffer: async () => data.slice().buffer as ArrayBuffer }
  }
  async createWritable() {
    this.owner.checkWritable()
    const chunks: Uint8Array[] = []
    let aborted = false
    return {
      write: async (part: BufferSource | Blob) => {
        if (this.owner.root.failWrites) throw new DOMException('disk full', 'QuotaExceededError')
        chunks.push(part instanceof Uint8Array ? part.slice() : new Uint8Array(part as ArrayBuffer))
      },
      close: async () => {
        if (aborted) return
        const size = chunks.reduce((n, c) => n + c.byteLength, 0)
        const out = new Uint8Array(size)
        let at = 0
        for (const chunk of chunks) {
          out.set(chunk, at)
          at += chunk.byteLength
        }
        this.data = out
        this.writes++
      },
      abort: async () => {
        aborted = true
      },
    }
  }
}

export class FakeDir implements DirectoryHandleLike {
  readonly kind = 'directory' as const
  readonly children = new Map<string, FakeDir | FakeFile>()
  permission: PermissionState = 'granted'
  /** What requestPermission answers (the user's click on the browser's prompt). */
  answer: PermissionState = 'granted'
  failWrites = false
  readonly root: FakeDir
  constructor(readonly name: string, root?: FakeDir) {
    this.root = root ?? this
  }
  checkWritable(): void {
    if (this.root.permission !== 'granted') throw new DOMException('permission', 'NotAllowedError')
  }
  async getDirectoryHandle(name: string, options: { create?: boolean } = {}): Promise<FakeDir> {
    checkName(name)
    const found = this.children.get(name)
    if (found instanceof FakeDir) return found
    if (found) throw new DOMException('is a file', 'TypeMismatchError')
    if (!options.create) throw notFound(name)
    this.checkWritable()
    const dir = new FakeDir(name, this.root)
    this.children.set(name, dir)
    return dir
  }
  async getFileHandle(name: string, options: { create?: boolean } = {}): Promise<FakeFile> {
    checkName(name)
    const found = this.children.get(name)
    if (found instanceof FakeFile) return found
    if (found) throw new DOMException('is a folder', 'TypeMismatchError')
    if (!options.create) throw notFound(name)
    this.checkWritable()
    const file = new FakeFile(name, this)
    this.children.set(name, file)
    return file
  }
  async removeEntry(name: string): Promise<void> {
    this.checkWritable()
    if (!this.children.delete(name)) throw notFound(name)
  }
  async *entries(): AsyncIterableIterator<[string, FakeDir | FakeFile]> {
    for (const entry of [...this.children]) yield entry
  }
  async queryPermission(): Promise<PermissionState> {
    return this.root.permission
  }
  async requestPermission(): Promise<PermissionState> {
    this.root.permission = this.root.answer
    return this.root.permission
  }
  /** Test helper: a file's text by path ("a/b/c"), or null. */
  text(path: string): string | null {
    const parts = path.split('/')
    let dir: FakeDir = this
    for (const part of parts.slice(0, -1)) {
      const next = dir.children.get(part)
      if (!(next instanceof FakeDir)) return null
      dir = next
    }
    const file = dir.children.get(parts[parts.length - 1])
    return file instanceof FakeFile ? new TextDecoder().decode(file.data) : null
  }
  /** Test helper: names in a folder by path. */
  names(path = ''): string[] {
    let dir: FakeDir = this
    for (const part of path.split('/').filter(Boolean)) {
      const next = dir.children.get(part)
      if (!(next instanceof FakeDir)) return []
      dir = next
    }
    return [...dir.children.keys()].sort()
  }
}
