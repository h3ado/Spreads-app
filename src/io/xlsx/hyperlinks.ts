import type { ICellData, IDocumentData } from '@univerjs/presets'
import { rangeName } from '../a1'
import { type ExportContext, type ImportContext, quoteSheetName, splitSheetRef } from './context'
import { DEFINED_NAME_RESOURCE, type UniverDefinedName } from './names'
import { REL } from './package'
import { parseArea } from './ranges'
import { cellDocument } from './richtext'
import { attr, attrNS, child, children, fragment, insertOrdered, NS, WORKSHEET_ORDER, xml } from './xml'

/**
 * Hyperlinks: web and mail links, links to a cell on another sheet, links to a
 * defined name.
 *
 * Univer stores a link inside the cell's rich text, as a custom range of type 0
 * (HYPERLINK) with `properties.url`. Internal targets use Univer's own URL forms:
 * `#gid=<sheetId>&range=A1` and `#rangeid=<definedNameId>`. Excel's tooltip has
 * no place in Univer's UI; it is kept in `properties.tooltip` so an export writes
 * it back.
 *
 * HYPERLINK() formulas are ordinary formulas and need nothing here.
 */

const PART = 'Hyperlinks'
const HYPERLINK_RANGE_TYPE = 0

interface LinkRange {
  startIndex: number
  endIndex: number
  rangeId: string
  rangeType: number
  properties: { url: string; tooltip?: string }
}

function linkCell(cell: ICellData, url: string, tooltip: string | null, fallbackText: string, id: string): ICellData {
  const shown = cell.p?.body?.dataStream?.replace(/\r\n$/, '') ?? (cell.v !== undefined && cell.v !== null && cell.v !== '' ? String(cell.v) : fallbackText)
  const p: IDocumentData = cell.p ? structuredClone(cell.p) : cellDocument(shown)
  const body = p.body!
  const end = Math.max(0, body.dataStream.replace(/\r\n$/, '').length - 1)
  const range: LinkRange = { startIndex: 0, endIndex: end, rangeId: id, rangeType: HYPERLINK_RANGE_TYPE, properties: tooltip ? { url, tooltip } : { url } }
  body.customRanges = [...(body.customRanges ?? []), range as never]
  const out: ICellData = { ...cell, p }
  if (out.v === undefined || out.v === null || out.v === '') {
    out.v = shown
    out.t = 1
  }
  return out
}

export async function importHyperlinks(ctx: ImportContext): Promise<void> {
  const names = Object.values((ctx.resources[DEFINED_NAME_RESOURCE] ?? {}) as Record<string, UniverDefinedName>)
  let n = 0
  for (const sheet of ctx.sheets) {
    for (const el of children(child(sheet.doc?.documentElement, 'hyperlinks'), 'hyperlink')) {
      const area = parseArea(attr(el, 'ref') ?? '')
      if (!area) continue
      const tooltip = attr(el, 'tooltip')
      const rel = await ctx.pkg.rel(sheet.path, attrNS(el, NS.r, 'id'))
      // Some writers put an in-workbook target in the relationship as "#Sheet!A1".
      const relIsInternal = rel?.external && rel.target.startsWith('#')
      const location = relIsInternal ? rel.target.slice(1) : attr(el, 'location')
      let url: string | null = null
      if (rel && !relIsInternal) url = rel.target + (location ? `#${location}` : '')
      else if (location) {
        const { sheet: targetName, ref } = splitSheetRef(location.replace(/^#/, ''))
        const target = targetName ? ctx.sheets.find((candidate) => candidate.name === targetName) : null
        const targetArea = parseArea(ref)
        if (target && targetArea) url = `#gid=${target.id}&range=${rangeName(targetArea)}`
        else if (!targetName) {
          const name = names.find((candidate) => candidate.name.toLowerCase() === ref.toLowerCase() && (candidate.localSheetId === 'AllDefaultWorkbook' || candidate.localSheetId === sheet.id))
          if (name) url = `#rangeid=${name.id}`
        }
        if (!url) {
          ctx.report.dropped(PART, `A link to "${location}" points at nothing in this workbook and was left out`)
          continue
        }
      }
      if (!url) continue
      if (area.endRow > area.startRow || area.endColumn > area.startColumn) {
        ctx.report.approximated(PART, 'A link covering several cells was attached to its first cell only')
      }
      const rows = (sheet.data.cellData ??= {}) as Record<number, Record<number, ICellData>>
      const existing = rows[area.startRow]?.[area.startColumn] ?? {}
      if (existing.f) {
        ctx.report.dropped(PART, 'A link on a formula cell was left out (the formula was kept)')
        continue
      }
      ;(rows[area.startRow] ??= {})[area.startColumn] = linkCell(existing, url, tooltip, attr(el, 'display') ?? url, `link-x${++n}`)
      if (tooltip) ctx.report.info(PART, 'Link tooltips are kept for export but not shown in this app')
    }
  }
}

export async function exportHyperlinks(ctx: ExportContext): Promise<void> {
  const names = (ctx.resources[DEFINED_NAME_RESOURCE] ?? {}) as Record<string, UniverDefinedName>
  for (const sheet of ctx.sheets) {
    const items: string[] = []
    for (const [rowKey, row] of Object.entries(sheet.data.cellData ?? {})) {
      for (const [colKey, cell] of Object.entries((row ?? {}) as Record<string, ICellData | undefined>)) {
        const links = (cell?.p?.body?.customRanges ?? []).filter((range) => range.rangeType === HYPERLINK_RANGE_TYPE && (range.properties as { url?: string } | undefined)?.url) as unknown as LinkRange[]
        if (!links.length) continue
        if (links.length > 1) ctx.report.approximated(PART, 'A cell with several links was exported with its first link only (Excel allows one per cell)')
        const length = cell!.p!.body!.dataStream.replace(/\r\n$/, '').length
        if (links[0].startIndex > 0 || links[0].endIndex < length - 1) ctx.report.approximated(PART, 'A link on part of a cell\'s text now covers the whole cell')
        const ref = rangeName({ startRow: Number(rowKey), endRow: Number(rowKey), startColumn: Number(colKey), endColumn: Number(colKey) })
        const { url, tooltip } = links[0].properties
        const internal = /^#gid=([^&]+)&range=([^&]+)/.exec(url)
        const named = /^#rangeid=(.+)$/.exec(url)
        if (internal) {
          const target = ctx.sheets.find((candidate) => candidate.id === internal[1])
          if (!target) {
            ctx.report.dropped(PART, 'A link to a deleted sheet was left out')
            continue
          }
          items.push(xml('hyperlink', { ref, location: `${quoteSheetName(target.name)}!${internal[2]}`, tooltip, display: undefined }))
        } else if (named) {
          const name = names[named[1]]
          if (!name) {
            ctx.report.dropped(PART, 'A link to a deleted name was left out')
            continue
          }
          items.push(xml('hyperlink', { ref, location: name.name, tooltip }))
        } else {
          const id = await ctx.pkg.addRel(sheet.path, REL.hyperlink, url, true)
          items.push(`<hyperlink ref="${ref}" r:id="${id}"${tooltip ? ` tooltip="${tooltip.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')}"` : ''}/>`)
        }
      }
    }
    if (!items.length) continue
    const [el] = fragment(sheet.doc, xml('hyperlinks', {}, ...items), { r: NS.r })
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
  }
}
