/**
 * Cell references in Claude's replies as links (model review: "Explain this number",
 * "Audit this model"). A reference becomes a link only when the app itself put it in
 * what it sent: the cells and ranges of an explanation payload or the findings of an
 * audit tool. Anything else the reply mentions, including references copied from cell
 * text, stays plain text. The result is plain data the panel turns into React
 * elements, so a reply (or workbook text quoted in it) can never inject HTML.
 *
 * Pure: no engine, no DOM.
 */
import { parseA1 } from '../a1'

/** A linked cell or range, by sheet id (sheet names can change after the payload was built). */
export interface LinkTarget {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export type RefPiece = { type: 'text'; text: string } | { type: 'ref'; text: string; target: LinkTarget }

const MAX_REFS = 5_000

const keyOf = (sheet: string, b: { startRow: number; endRow: number; startColumn: number; endColumn: number }) =>
  `${sheet.toLowerCase()}!${b.startRow},${b.startColumn}:${b.endRow},${b.endColumn}`

/** The references the app sent to Claude in this conversation, by sheet name and bounds. */
export class RefIndex {
  private readonly targets = new Map<string, LinkTarget>()
  /** The sheet a bare `B7` means (the explained cell's sheet); null: bare references never link. */
  defaultSheet: string | null = null
  /** The workbook the references belong to. */
  unitId: string | null = null

  add(sheetName: string, target: LinkTarget): void {
    if (this.targets.size >= MAX_REFS) return
    this.targets.set(keyOf(sheetName, target), { ...target })
  }

  /** Adds an A1 text such as `Model!B7` or `'My sheet'!A1:A9`; `sheetId` maps a name to its id. */
  addText(text: string, sheetId: (name: string) => string | null): boolean {
    const range = parseA1(text)
    const sheet = range?.sheet ?? this.defaultSheet
    if (!range || !sheet) return false
    const id = sheetId(sheet)
    if (!id) return false
    this.add(sheet, { sheetId: id, startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn })
    return true
  }

  /** The target of a reference as written in a reply, or null when the app did not send it. */
  resolve(text: string): LinkTarget | null {
    const range = parseA1(text)
    if (!range) return null
    const sheet = range.sheet ?? this.defaultSheet
    if (!sheet) return null
    return this.targets.get(keyOf(sheet, range)) ?? null
  }

  get size(): number {
    return this.targets.size
  }

  clear(): void {
    this.targets.clear()
    this.defaultSheet = null
    this.unitId = null
  }
}

/**
 * A1 references as Claude writes them: optional sheet (bare or quoted), a cell, an optional
 * second cell. Column letters in capitals, as the app and Claude write them.
 */
const REF = /(?:(?:'(?:[^'\n]|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\$?[A-Z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Z]{1,3}\$?[0-9]{1,7})?/g

/** Splits text into plain runs and links to references the index knows. */
export function linkifyRefs(text: string, index: RefIndex): RefPiece[] {
  if (!index.size || !text) return text ? [{ type: 'text', text }] : []
  const out: RefPiece[] = []
  let last = 0
  REF.lastIndex = 0
  for (let match = REF.exec(text); match; match = REF.exec(text)) {
    const start = match.index
    const end = start + match[0].length
    const before = start > 0 ? text[start - 1] : ''
    const after = text[end] ?? ''
    // Part of a longer word or name (ABC12X, Total.B2, =FOO(), a1B2…): not a reference.
    if (/[A-Za-z0-9_.$!]/.test(before) || /[A-Za-z0-9_(]/.test(after)) continue
    const target = index.resolve(match[0])
    if (!target) continue
    if (start > last) out.push({ type: 'text', text: text.slice(last, start) })
    out.push({ type: 'ref', text: match[0], target })
    last = end
  }
  if (last < text.length) out.push({ type: 'text', text: text.slice(last) })
  return out
}

/**
 * The references of the open conversation, shared by the explain payload, the `explain_cell`
 * chat tool and the audit tools. Cleared when the conversation is (new conversation, another
 * workbook).
 */
export const conversationRefs = new RefIndex()

/**
 * Adds references the app sent to Claude to the conversation's index (a different
 * workbook's references are dropped first). `defaultSheet` is the sheet a bare `B7` means.
 */
export function rememberRefs(unitId: string, defaultSheet: string | null, refs: ReadonlyArray<{ sheetName: string; target: LinkTarget }>): void {
  if (conversationRefs.unitId !== unitId) {
    conversationRefs.clear()
    conversationRefs.unitId = unitId
  }
  if (defaultSheet && !conversationRefs.defaultSheet) conversationRefs.defaultSheet = defaultSheet
  for (const ref of refs) conversationRefs.add(ref.sheetName, ref.target)
}
