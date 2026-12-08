import { parseCell, rangeName } from '../a1'
import type { ExportContext, ExportSheet, ImportContext, ImportSheet } from './context'
import { CONTENT_TYPE, REL } from './package'
import { attr, attrNS, boolAttr, child, children, descendants, fragment, insertOrdered, NS, parseXml, path, text, unescapeOoxml, WORKSHEET_ORDER, xml, xmlText } from './xml'

/**
 * Notes (Excel's legacy comments) and threaded comments.
 *
 * - Notes: Univer's SHEET_NOTE_PLUGIN resource,
 *   `{ [sheetId]: { [row]: { [col]: { id, row, col, width, height, note, show } } } }`.
 *   In the file: xl/commentsN.xml (text and author) plus a VML drawing (box size,
 *   whether it is shown).
 * - Threaded comments: Univer's SHEET_UNIVER_THREAD_COMMENT_PLUGIN resource,
 *   `{ [sheetId]: [{ id, threadId, ref, dT, personId, authorName, text, resolved,
 *   children: [replies] }] }`. In the file: xl/threadedComments/threadedCommentN.xml
 *   with authors in xl/persons/person.xml. Excel also writes a legacy comment for
 *   each thread so older versions show something; this export does the same, and the
 *   import ignores those fallbacks.
 */

export const NOTE_RESOURCE = 'SHEET_NOTE_PLUGIN'
export const THREAD_RESOURCE = 'SHEET_UNIVER_THREAD_COMMENT_PLUGIN'
const PART = 'Comments'
const PX_PER_PT = 4 / 3

export interface UniverNote {
  id: string
  row: number
  col: number
  width: number
  height: number
  note: string
  show: boolean
}

interface DocumentBody {
  dataStream: string
  textRuns: unknown[]
  paragraphs: Array<{ startIndex: number }>
  customRanges: unknown[]
  customBlocks: unknown[]
  sectionBreaks: unknown[]
}

export interface UniverThreadComment {
  id: string
  threadId: string
  ref?: string
  dT: string
  personId: string
  authorName?: string
  text: DocumentBody
  attachments?: string[]
  resolved?: boolean
  parentId?: string
  subUnitId?: string
  unitId?: string
  children?: UniverThreadComment[]
}

function body(value: string): DocumentBody {
  const stream = value.replace(/\r\n|\n/g, '\r')
  return { dataStream: `${stream}\r\n`, textRuns: [], paragraphs: [{ startIndex: stream.length }], customRanges: [], customBlocks: [], sectionBreaks: [] }
}

function bodyText(value: DocumentBody | undefined): string {
  return (value?.dataStream ?? '').replace(/\r\n$/, '').replace(/\r/g, '\n')
}

/** Univer's comment time format: 2026/12/08 14:33. */
function univerTime(iso: string | null): string {
  const date = iso ? new Date(iso) : new Date()
  const d = Number.isNaN(date.getTime()) ? new Date() : date
  const pad = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`
}

function isoTime(univer: string | undefined): string {
  const m = /^(\d{4})\/(\d{1,2})\/(\d{1,2})\s+(\d{1,2}):(\d{2})/.exec(univer ?? '')
  const d = m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]), Number(m[5])) : new Date()
  const pad = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:00.00`
}

/** Text of a rich-text element (<text> with <r><t> runs or a plain <t>), phonetic runs left out. */
export function richText(el: Element | null): string {
  if (!el) return ''
  const runs = children(el, 'r')
  const parts = runs.length ? runs.map((run) => text(child(run, 't'))) : [text(child(el, 't'))]
  return unescapeOoxml(parts.join(''))
}

interface VmlNote { width: number; height: number; show: boolean }

/** Box sizes and visibility of notes, from the sheet's VML drawing, by "row,col". */
async function readVml(ctx: ImportContext, sheet: ImportSheet): Promise<Map<string, VmlNote>> {
  const out = new Map<string, VmlNote>()
  const legacy = child(sheet.doc?.documentElement, 'legacyDrawing')
  const rel = await ctx.pkg.rel(sheet.path, attrNS(legacy, NS.r, 'id'))
  const source = rel ? await ctx.pkg.text(rel.target) : null
  if (!source) return out
  // Old Excel VML is not always well-formed (bare <br>); repair the usual offender before parsing.
  const doc = parseXml(source.replace(/<br>/g, '<br/>'))
  if (!doc) return out
  for (const shape of descendants(doc, 'shape')) {
    const data = child(shape, 'ClientData')
    if (attr(data, 'ObjectType') !== 'Note') continue
    const row = Number(text(child(data, 'Row')))
    const col = Number(text(child(data, 'Column')))
    const style = attr(shape, 'style') ?? ''
    const size = (name: string) => {
      const m = new RegExp(`(?:^|;)\\s*${name}:\\s*([\\d.]+)(pt|px|in)?`).exec(style)
      if (!m) return null
      const n = Number(m[1])
      return m[2] === 'px' ? n : m[2] === 'in' ? n * 96 : n * PX_PER_PT
    }
    out.set(`${row},${col}`, {
      width: Math.round(size('width') ?? 144),
      height: Math.round(size('height') ?? 79),
      show: child(data, 'Visible') !== null && !/visibility:\s*hidden/.test(style),
    })
  }
  return out
}

export async function importComments(ctx: ImportContext): Promise<void> {
  const notes: Record<string, Record<number, Record<number, UniverNote>>> = {}
  const threads: Record<string, UniverThreadComment[]> = {}

  // People who wrote threaded comments.
  const persons = new Map<string, string>()
  for (const rel of await ctx.pkg.relsOfType(ctx.workbookPath, REL.person)) {
    for (const person of children((await ctx.pkg.xml(rel.target))?.documentElement, 'person')) {
      persons.set(attr(person, 'id') ?? '', attr(person, 'displayName') ?? 'Unknown')
    }
  }

  let noteCount = 0
  for (const sheet of ctx.sheets) {
    const threaded = new Set<string>()
    for (const rel of await ctx.pkg.relsOfType(sheet.path, REL.threadedComment)) {
      const doc = await ctx.pkg.xml(rel.target)
      const all = children(doc?.documentElement, 'threadedComment')
      const roots = new Map<string, UniverThreadComment>()
      for (const el of all) {
        const ref = attr(el, 'ref') ?? 'A1'
        const id = attr(el, 'id') ?? `tc-${roots.size}`
        const parentId = attr(el, 'parentId')
        const personId = attr(el, 'personId') ?? ''
        const comment: UniverThreadComment = {
          id,
          threadId: parentId ?? id,
          dT: univerTime(attr(el, 'dT')),
          personId,
          authorName: persons.get(personId) ?? 'Unknown',
          text: body(unescapeOoxml(text(child(el, 'text')))),
          attachments: [],
        }
        if (children(child(el, 'mentions'), 'mention').length) ctx.report.approximated(PART, '@mentions in threaded comments were imported as plain text')
        if (parentId) {
          const root = roots.get(parentId)
          if (root) root.children!.push({ ...comment, parentId, subUnitId: sheet.id })
          continue
        }
        Object.assign(comment, { ref, subUnitId: sheet.id, children: [] })
        if (boolAttr(el, 'done')) comment.resolved = true
        roots.set(id, comment)
        threaded.add(ref.toUpperCase())
      }
      if (roots.size) threads[sheet.id] = [...(threads[sheet.id] ?? []), ...roots.values()]
    }

    const vml = await readVml(ctx, sheet)
    for (const rel of await ctx.pkg.relsOfType(sheet.path, REL.comments)) {
      const doc = await ctx.pkg.xml(rel.target)
      for (const el of children(path(doc?.documentElement, 'commentList'), 'comment')) {
        const ref = attr(el, 'ref') ?? ''
        // The legacy copy Excel writes next to every threaded comment.
        if (threaded.has(ref.toUpperCase())) continue
        const cell = parseCell(ref.split(':')[0])
        if (!cell) continue
        const box = vml.get(`${cell.row},${cell.column}`)
        ;((notes[sheet.id] ??= {})[cell.row] ??= {})[cell.column] = {
          id: `note-x${++noteCount}`,
          row: cell.row,
          col: cell.column,
          width: box?.width ?? 192,
          height: box?.height ?? 105,
          note: richText(child(el, 'text')),
          show: box?.show ?? false,
        }
        if (children(child(el, 'text'), 'r').some((run) => child(run, 'rPr'))) {
          ctx.report.approximated(PART, 'Formatting inside notes (bold author names, colours) was imported as plain text')
        }
      }
    }
  }
  if (Object.keys(notes).length) ctx.resources[NOTE_RESOURCE] = notes
  if (Object.keys(threads).length) ctx.resources[THREAD_RESOURCE] = threads
}

// ------------------------------------------------------------------ export

/** A GUID in Excel's form, derived from a string so the same id always gives the same GUID. */
function guidOf(seed: string): string {
  let h1 = 0x811c9dc5
  let h2 = 0x01000193
  for (let i = 0; i < seed.length; i++) {
    h1 = Math.imul(h1 ^ seed.charCodeAt(i), 16777619) >>> 0
    h2 = Math.imul(h2 + seed.charCodeAt(i), 2654435761) >>> 0
  }
  const hex = (n: number) => n.toString(16).toUpperCase().padStart(8, '0')
  const a = hex(h1)
  const b = hex(h2)
  const c = hex(Math.imul(h1 ^ h2, 2246822519) >>> 0)
  const d = hex(Math.imul(h2 ^ 0x5bd1e995, h1 | 1) >>> 0)
  return `{${a}-${b.slice(0, 4)}-4${b.slice(5, 8)}-8${c.slice(1, 4)}-${c.slice(4)}${d}}`
}

interface LegacyEntry { row: number; col: number; author: string; text: string; width: number; height: number; show: boolean }

function vmlShape(entry: LegacyEntry, shapeId: number): string {
  const widthPt = (entry.width / PX_PER_PT).toFixed(2)
  const heightPt = (entry.height / PX_PER_PT).toFixed(2)
  const cols = Math.max(1, Math.round(entry.width / 64))
  const rows = Math.max(1, Math.round(entry.height / 20))
  const top = Math.max(0, entry.row - 1)
  const anchor = [entry.col + 1, 15, top, 10, entry.col + 1 + cols, 15, top + rows, 4].join(', ')
  return `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:${widthPt}pt;height:${heightPt}pt;z-index:${shapeId % 1024};visibility:${entry.show ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">`
    + '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
    + '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
    + `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${entry.row}</x:Row><x:Column>${entry.col}</x:Column>${entry.show ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`
}

async function writeLegacy(ctx: ExportContext, sheet: ExportSheet, entries: LegacyEntry[]): Promise<void> {
  const authors = [...new Set(entries.map((entry) => entry.author))]
  const commentsPath = ctx.pkg.freePath((n) => `xl/comments${n}.xml`)
  const list = entries.map((entry) => xml('comment', {
    ref: rangeName({ startRow: entry.row, endRow: entry.row, startColumn: entry.col, endColumn: entry.col }),
    authorId: authors.indexOf(entry.author),
    shapeId: 0,
    // Excel pairs a thread's legacy copy with the thread through this id.
    'xr:uid': entry.author.startsWith('tc=') ? entry.author.slice(3) : undefined,
  },
    xml('text', {}, xml('r', {}, xml('rPr', {}, xml('sz', { val: 9 }), xml('rFont', { val: 'Tahoma' }), xml('family', { val: 2 })), xmlText('t', entry.text)))))
  ctx.pkg.setText(commentsPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml('comments', { xmlns: NS.main, 'xmlns:mc': NS.mc, 'mc:Ignorable': 'xr', 'xmlns:xr': 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision' },
    xml('authors', {}, ...authors.map((author) => xmlText('author', author))), xml('commentList', {}, ...list))}`)
  await ctx.pkg.addOverride(commentsPath, CONTENT_TYPE.comments)
  await ctx.pkg.addRel(sheet.path, REL.comments, commentsPath)

  const vmlPath = ctx.pkg.freePath((n) => `xl/drawings/vmlDrawing${n}.vml`)
  const block = sheet.index + 1
  const shapes = entries.map((entry, i) => vmlShape(entry, block * 1024 + i + 1)).join('')
  ctx.pkg.setText(vmlPath, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`
    + `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>`
    + '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
    + `${shapes}</xml>`)
  await ctx.pkg.addDefault('vml', CONTENT_TYPE.vml)
  const id = await ctx.pkg.addRel(sheet.path, REL.vmlDrawing, vmlPath)
  const [el] = fragment(sheet.doc, `<legacyDrawing r:id="${id}"/>`, { r: NS.r })
  insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
}

export async function exportComments(ctx: ExportContext): Promise<void> {
  const notes = ctx.resources[NOTE_RESOURCE] as Record<string, Record<string, Record<string, UniverNote>>> | undefined
  const threads = ctx.resources[THREAD_RESOURCE] as Record<string, UniverThreadComment[]> | undefined
  const persons = new Map<string, { id: string; name: string }>()

  for (const sheet of ctx.sheets) {
    const legacy: LegacyEntry[] = []
    const threadCells = new Set<string>()
    const roots = (threads?.[sheet.id] ?? []).filter((comment) => comment?.ref && comment.text)
    const threadMarkup: string[] = []
    for (const root of roots) {
      const cell = parseCell(root.ref!)
      if (!cell) continue
      const key = `${cell.row},${cell.column}`
      if (threadCells.has(key)) {
        ctx.report.approximated(PART, 'Two comment threads on one cell were merged into one thread')
      }
      threadCells.add(key)
      const rootGuid = guidOf(`${sheet.id}:${root.id}`)
      const entries = [root, ...(root.children ?? [])]
      for (const [i, comment] of entries.entries()) {
        const name = comment.authorName || 'User'
        const personKey = comment.personId || name
        if (!persons.has(personKey)) persons.set(personKey, { id: guidOf(`person:${personKey}`), name })
        threadMarkup.push(xml('threadedComment', {
          ref: rangeName({ startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }),
          dT: isoTime(comment.dT),
          personId: persons.get(personKey)!.id,
          id: i === 0 ? rootGuid : guidOf(`${sheet.id}:${comment.id}`),
          parentId: i === 0 ? undefined : rootGuid,
          done: i === 0 && root.resolved ? 1 : undefined,
        }, xmlText('text', bodyText(comment.text))))
      }
      const fallback = ['[Threaded comment]', '', 'Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924', '',
        ...entries.map((comment, i) => `${i === 0 ? 'Comment' : 'Reply'}:\n    ${bodyText(comment.text)}`)].join('\n')
      legacy.push({ row: cell.row, col: cell.column, author: `tc=${rootGuid}`, text: fallback, width: 144, height: 80, show: false })
    }

    for (const [rowKey, row] of Object.entries(notes?.[sheet.id] ?? {})) {
      for (const [colKey, note] of Object.entries(row ?? {})) {
        if (!note || typeof note.note !== 'string') continue
        const r = Number(rowKey)
        const c = Number(colKey)
        if (threadCells.has(`${r},${c}`)) {
          ctx.report.dropped(PART, 'A note on a cell that also has a comment thread was left out (Excel allows one per cell)')
          continue
        }
        legacy.push({ row: r, col: c, author: 'Author', text: note.note, width: note.width || 192, height: note.height || 105, show: Boolean(note.show) })
      }
    }
    if (!legacy.length) continue
    legacy.sort((a, b) => a.row - b.row || a.col - b.col)
    await writeLegacy(ctx, sheet, legacy)

    if (threadMarkup.length) {
      const threadPath = ctx.pkg.freePath((n) => `xl/threadedComments/threadedComment${n}.xml`)
      ctx.pkg.setText(threadPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${NS.threaded}" xmlns:x="${NS.main}">${threadMarkup.join('')}</ThreadedComments>`)
      await ctx.pkg.addOverride(threadPath, CONTENT_TYPE.threadedComment)
      await ctx.pkg.addRel(sheet.path, REL.threadedComment, threadPath)
    }
  }

  if (persons.size) {
    const personPath = 'xl/persons/person.xml'
    ctx.pkg.setText(personPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<personList xmlns="${NS.threaded}" xmlns:x="${NS.main}">${[...persons.values()]
      .map((person) => xml('person', { displayName: person.name, id: person.id, userId: person.name, providerId: 'None' })).join('')}</personList>`)
    await ctx.pkg.addOverride(personPath, CONTENT_TYPE.person)
    await ctx.pkg.addRel(ctx.workbookPath, REL.person, personPath)
  }
}
