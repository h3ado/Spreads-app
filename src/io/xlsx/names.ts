import type { ExportContext, ImportContext } from './context'
import { addFormulaPrefixes, stripFormulaPrefixes } from './formulas'
import { attr, boolAttr, children, fragment, insertOrdered, path, text, unescapeOoxml, WORKBOOK_ORDER, xml } from './xml'

/**
 * Defined names: workbook- and sheet-scoped names for ranges, constants, formulas
 * and LAMBDAs, including hidden ones.
 *
 * Univer keeps them in the SHEET_DEFINED_NAME_PLUGIN resource as
 * `{ [id]: { id, name, formulaOrRefString, localSheetId, hidden?, comment? } }`,
 * where a plain reference is stored without "=" and anything else with it, and
 * `localSheetId` is a sheet id or 'AllDefaultWorkbook'.
 *
 * Excel's built-in names (`_xlnm.Print_Area`, `_xlnm.Print_Titles`) belong to the
 * print settings and are handed to print.ts; `_xlnm._FilterDatabase` is rebuilt
 * from the AutoFilter on export.
 */

export const DEFINED_NAME_RESOURCE = 'SHEET_DEFINED_NAME_PLUGIN'
export const WORKBOOK_SCOPE = 'AllDefaultWorkbook'

export interface UniverDefinedName {
  id: string
  name: string
  formulaOrRefString: string
  localSheetId?: string
  hidden?: boolean
  comment?: string
}

/** A name as read from the file, before Univer's shape. */
export interface FileDefinedName {
  name: string
  /** Sheet index (0-based, workbook order) for sheet-scoped names. */
  localSheetId: number | null
  hidden: boolean
  comment: string | null
  /** Formula text as stored (with storage prefixes, without "="). */
  formula: string
}

const SHEET = String.raw`(?:'(?:[^']|'')+'|[A-Za-z0-9_.À-￿]+)`
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d+`
const PLAIN_REFERENCE = new RegExp(String.raw`^${SHEET}!(?:${CELL}(?::${CELL})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)$`)

/** True for `Sheet1!$A$1:$B$4`-style text: Univer stores those without "=". */
export function isPlainReference(formula: string): boolean {
  return PLAIN_REFERENCE.test(formula.replace(/^=/, '').trim())
}

/** Reads <definedNames>. Built-in names are returned too; callers pick what they handle. */
export function readDefinedNames(workbookDoc: Document | null): FileDefinedName[] {
  return children(path(workbookDoc?.documentElement, 'definedNames'), 'definedName').map((el) => {
    const local = attr(el, 'localSheetId')
    return {
      name: attr(el, 'name') ?? '',
      localSheetId: local !== null && /^\d+$/.test(local) ? Number(local) : null,
      hidden: boolAttr(el, 'hidden'),
      comment: attr(el, 'comment'),
      formula: unescapeOoxml(text(el)).trim(),
    }
  }).filter((name) => name.name)
}

export function importDefinedNames(ctx: ImportContext): void {
  const names: Record<string, UniverDefinedName> = {}
  let n = 0
  for (const item of readDefinedNames(ctx.workbookDoc)) {
    if (item.name.startsWith('_xlnm.')) {
      // Print_Area and Print_Titles are read by print.ts; _FilterDatabase is the AutoFilter's own range.
      if (!['_xlnm.Print_Area', '_xlnm.Print_Titles', '_xlnm._FilterDatabase'].includes(item.name)) {
        ctx.report.dropped('Defined names', `Built-in name ${item.name.slice(6)} is not used by this app and was left out`)
      }
      continue
    }
    if (item.name.startsWith('_xleta.')) {
      ctx.report.dropped('Defined names', `Name ${item.name} (an Excel internal helper) was left out`)
      continue
    }
    const sheet = item.localSheetId !== null ? ctx.sheets.find((candidate) => candidate.index === item.localSheetId) : undefined
    if (item.localSheetId !== null && !sheet) {
      ctx.report.dropped('Defined names', `Name ${item.name} belongs to a sheet that could not be imported`)
      continue
    }
    const formula = stripFormulaPrefixes(item.formula)
    if (/\[\d+\]/.test(formula)) {
      ctx.report.approximated('Defined names', `Name ${item.name} refers to another workbook; the reference is kept as text and will show #REF! until that link exists`)
    }
    const id = `name-x${++n}`
    names[id] = {
      id,
      name: item.name,
      formulaOrRefString: isPlainReference(formula) ? formula : `=${formula}`,
      localSheetId: sheet ? sheet.id : WORKBOOK_SCOPE,
      ...(item.hidden ? { hidden: true } : {}),
      ...(item.comment ? { comment: item.comment } : {}),
    }
    if (item.hidden) ctx.report.info('Defined names', 'Hidden names were imported; they appear in Name Manager')
  }
  if (Object.keys(names).length) ctx.resources[DEFINED_NAME_RESOURCE] = names
}

/** Names collected during export; written into workbook.xml in one go by `writeDefinedNames`. */
export interface ExportName {
  name: string
  /** Sheet index for sheet-scoped names. */
  localSheetId?: number
  hidden?: boolean
  comment?: string
  /** Formula text as typed (no "="): prefixes are added when written. */
  formula: string
}

const pending = new WeakMap<ExportContext, ExportName[]>()

export function addExportName(ctx: ExportContext, name: ExportName): void {
  const list = pending.get(ctx) ?? []
  // One name per scope: later additions of the same name and scope replace earlier ones.
  const at = list.findIndex((item) => item.name.toLowerCase() === name.name.toLowerCase() && item.localSheetId === name.localSheetId)
  if (at >= 0) list[at] = name
  else list.push(name)
  pending.set(ctx, list)
}

export function exportDefinedNames(ctx: ExportContext): void {
  const stored = ctx.resources[DEFINED_NAME_RESOURCE] as Record<string, UniverDefinedName> | undefined
  for (const item of Object.values(stored ?? {})) {
    if (!item?.name || !item.formulaOrRefString) continue
    let localSheetId: number | undefined
    if (item.localSheetId && item.localSheetId !== WORKBOOK_SCOPE) {
      const sheet = ctx.sheets.find((candidate) => candidate.id === item.localSheetId)
      if (!sheet) continue
      localSheetId = sheet.index
    }
    addExportName(ctx, {
      name: item.name,
      localSheetId,
      hidden: item.hidden,
      comment: item.comment,
      formula: item.formulaOrRefString.replace(/^=/, ''),
    })
  }
}

/** Runs last: every part that adds names (print areas, filters) has done so. */
export function writeDefinedNames(ctx: ExportContext): void {
  const list = pending.get(ctx) ?? []
  const root = ctx.workbookDoc.documentElement
  if (!list.length) return
  // Excel lists names sorted, built-in names (_xlnm.) among them by their full text.
  const sorted = [...list].sort((a, b) => a.name.toLowerCase().localeCompare(b.name.toLowerCase()) || (a.localSheetId ?? -1) - (b.localSheetId ?? -1))
  const markup = xml('definedNames', {}, ...sorted.map((item) => {
    const open = xml('definedName', {
      name: item.name,
      comment: item.comment || undefined,
      localSheetId: item.localSheetId,
      hidden: item.hidden ? 1 : undefined,
    }).replace(/\/>$/, '>')
    // Text content: escape it through the same builder by wrapping.
    return `${open}${escapeText(addFormulaPrefixes(item.formula))}</definedName>`
  }))
  const [el] = fragment(ctx.workbookDoc, markup)
  insertOrdered(root, el, WORKBOOK_ORDER)
}

function escapeText(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}
