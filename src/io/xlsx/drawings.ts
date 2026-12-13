import type { IWorksheetData } from '@univerjs/presets'
import type { ExportContext, ExportSheet, ImportContext, ImportSheet } from './context'
import { CONTENT_TYPE, REL } from './package'
import { attr, attrNS, child, children, descendants, fragment, insertOrdered, NS, numAttr, path, text, WORKSHEET_ORDER, xml } from './xml'

/**
 * Drawings: pictures and charts floating over the grid, and their anchors.
 *
 * Univer's SHEET_DRAWING_PLUGIN resource is `{ [sheetId]: { data: { [drawingId]:
 * drawing }, order: [drawingId] } }`. A picture has drawingType 0, a data-URL
 * `source` and `imageSourceType: 'URL'`; a chart is a floating DOM drawing
 * (drawingType 8, componentKey 'sheet-chart', `data.spec` = ChartSpec). Every
 * drawing carries `transform` (pixels from the sheet's top-left corner, row and
 * column headers included) and `axisAlignSheetTransform` (cell markers with pixel
 * offsets, the same idea as Excel's anchors). `anchorType` is Excel's editAs:
 * '1' move and size with cells (twoCell), '0' move only (oneCell), '2' neither
 * (absolute).
 *
 * In the file a sheet has at most one drawing part (xl/drawings/drawingN.xml) with
 * one anchor per object; pictures point at xl/media, charts at xl/charts.
 */

export const DRAWING_RESOURCE = 'SHEET_DRAWING_PLUGIN'
const PART = 'Pictures'
export const EMU_PER_PX = 9525
/** Univer's default header sizes, which `transform` coordinates include. */
const ROW_HEADER_PX = 46
const COLUMN_HEADER_PX = 20
const UNIVER_COLUMN_WIDTH = 88
const UNIVER_ROW_HEIGHT = 24

export const DRAWING_TYPE_IMAGE = 0
export const DRAWING_TYPE_DOM = 8

export interface Marker { column: number; columnOffset: number; row: number; rowOffset: number }

export interface Placement {
  anchorType: '0' | '1' | '2'
  from: Marker
  to: Marker
  /** Pixels, headers included, as Univer's `transform`. */
  left: number
  top: number
  width: number
  height: number
  angle: number
  flipX: boolean
  flipY: boolean
}

export interface UniverDrawing {
  unitId?: string
  subUnitId: string
  drawingId: string
  drawingType: number
  transform?: { left?: number; top?: number; width?: number; height?: number; angle?: number; flipX?: boolean; flipY?: boolean }
  axisAlignSheetTransform?: { from: Marker; to: Marker }
  anchorType?: '0' | '1' | '2'
  source?: string
  imageSourceType?: string
  componentKey?: string
  data?: unknown
  allowTransform?: boolean
  /** Alternative text (`descr` on `xdr:cNvPr`). */
  description?: string
  /** Office's "Mark as decorative": no alternative text needed. */
  decorative?: boolean
  [key: string]: unknown
}

export type DrawingResource = Record<string, { data: Record<string, UniverDrawing>; order: string[] }>

// ------------------------------------------------------------------ alternative text

/** Office's "Mark as decorative" extension inside `xdr:cNvPr`. */
const DECORATIVE_URI = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'
const NS_DECORATIVE = 'http://schemas.microsoft.com/office/drawing/2017/decorative'

/**
 * An object's alternative text from its `xdr:cNvPr`: `descr` (Excel's Alt Text box)
 * becomes the drawing's `description`, and Office's decorative mark `decorative`.
 * The legacy `title` attribute is used when there is no `descr`.
 */
export function altTextIn(object: Element | null | undefined): Pick<UniverDrawing, 'description' | 'decorative'> {
  const cNvPr = descendants(object, 'cNvPr')[0]
  if (!cNvPr) return {}
  const out: Pick<UniverDrawing, 'description' | 'decorative'> = {}
  const description = attr(cNvPr, 'descr') || attr(cNvPr, 'title')
  if (description) out.description = description
  if (descendants(cNvPr, 'decorative').some((el) => attr(el, 'val') !== '0')) out.decorative = true
  return out
}

/** `descr` for an exported object's `xdr:cNvPr` (omitted when there is no alt text). */
export function altTextAttrs(drawing: UniverDrawing | null | undefined): { descr?: string } {
  const description = typeof drawing?.description === 'string' ? drawing.description.trim() : ''
  return description ? { descr: description } : {}
}

/** The decorative mark as a `xdr:cNvPr` child, or '' when the object is not decorative. */
export function decorativeXml(drawing: UniverDrawing | null | undefined): string {
  return drawing?.decorative === true ? `<a:extLst><a:ext uri="${DECORATIVE_URI}"><adec:decorative xmlns:adec="${NS_DECORATIVE}" val="1"/></a:ext></a:extLst>` : ''
}

/** A complete `xdr:cNvPr` with the drawing's alt text. */
export function cNvPrXml(id: number, name: string, drawing: UniverDrawing | null | undefined, attrs: Record<string, string | number | undefined> = {}): string {
  return xml('xdr:cNvPr', { id, name, ...attrs, ...altTextAttrs(drawing) }, decorativeXml(drawing))
}

/** Column and row sizes in pixels as the app draws them, for turning markers into positions. */
export class SheetGeometry {
  constructor(private readonly sheet: Partial<IWorksheetData>) {}

  columnWidth(c: number): number {
    const column = this.sheet.columnData?.[c]
    if (column?.hd) return 0
    return column?.w ?? this.sheet.defaultColumnWidth ?? UNIVER_COLUMN_WIDTH
  }

  rowHeight(r: number): number {
    const row = this.sheet.rowData?.[r]
    if (row?.hd) return 0
    return row?.h ?? this.sheet.defaultRowHeight ?? UNIVER_ROW_HEIGHT
  }

  columnStart(c: number): number {
    let x = 0
    for (let i = 0; i < c; i++) x += this.columnWidth(i)
    return x
  }

  rowStart(r: number): number {
    let y = 0
    for (let i = 0; i < r; i++) y += this.rowHeight(i)
    return y
  }

  /** Grid pixel position (no headers) of a marker. */
  point(marker: Marker): { x: number; y: number } {
    return { x: this.columnStart(marker.column) + marker.columnOffset, y: this.rowStart(marker.row) + marker.rowOffset }
  }

  /** The marker at a grid pixel position. */
  marker(x: number, y: number): Marker {
    let column = 0
    let left = 0
    while (column < 16383 && left + this.columnWidth(column) <= x) left += this.columnWidth(column++)
    let row = 0
    let top = 0
    while (row < 1048575 && top + this.rowHeight(row) <= y) top += this.rowHeight(row++)
    return { column, columnOffset: Math.max(0, Math.round(x - left)), row, rowOffset: Math.max(0, Math.round(y - top)) }
  }
}

function markerIn(el: Element | null): Marker | null {
  if (!el) return null
  return {
    column: Number(text(child(el, 'col'))) || 0,
    columnOffset: Math.round((Number(text(child(el, 'colOff'))) || 0) / EMU_PER_PX),
    row: Number(text(child(el, 'row'))) || 0,
    rowOffset: Math.round((Number(text(child(el, 'rowOff'))) || 0) / EMU_PER_PX),
  }
}

/** Where an anchor puts its object, in the app's geometry. */
export function placementOf(anchor: Element, geometry: SheetGeometry, xfrm: Element | null): Placement | null {
  const kind = anchor.localName
  const ext = child(anchor, 'ext')
  const extSize = ext ? { width: (numAttr(ext, 'cx') ?? 0) / EMU_PER_PX, height: (numAttr(ext, 'cy') ?? 0) / EMU_PER_PX } : null
  let from: Marker | null
  let to: Marker | null = null
  let anchorType: Placement['anchorType']
  let x: number
  let y: number
  let width: number
  let height: number
  if (kind === 'absoluteAnchor') {
    const pos = child(anchor, 'pos')
    x = (numAttr(pos, 'x') ?? 0) / EMU_PER_PX
    y = (numAttr(pos, 'y') ?? 0) / EMU_PER_PX
    width = extSize?.width ?? 100
    height = extSize?.height ?? 100
    from = geometry.marker(x, y)
    anchorType = '2'
  } else {
    from = markerIn(child(anchor, 'from'))
    if (!from) return null
    ;({ x, y } = geometry.point(from))
    if (kind === 'twoCellAnchor') {
      to = markerIn(child(anchor, 'to'))
      const end = to ? geometry.point(to) : { x: x + 100, y: y + 100 }
      width = Math.max(1, end.x - x)
      height = Math.max(1, end.y - y)
      const editAs = attr(anchor, 'editAs') ?? 'twoCell'
      anchorType = editAs === 'oneCell' ? '0' : editAs === 'absolute' ? '2' : '1'
    } else {
      width = extSize?.width ?? 100
      height = extSize?.height ?? 100
      anchorType = '0'
    }
  }
  to ??= geometry.marker(x + width, y + height)
  return {
    anchorType,
    from,
    to,
    left: Math.round(x + ROW_HEADER_PX),
    top: Math.round(y + COLUMN_HEADER_PX),
    width: Math.round(width),
    height: Math.round(height),
    angle: (numAttr(xfrm, 'rot') ?? 0) / 60000,
    flipX: attr(xfrm, 'flipH') === '1',
    flipY: attr(xfrm, 'flipV') === '1',
  }
}

/** The position fields every Univer drawing needs. */
export function drawingPosition(placement: Placement): Pick<UniverDrawing, 'transform' | 'axisAlignSheetTransform' | 'anchorType'> {
  return {
    transform: { left: placement.left, top: placement.top, width: placement.width, height: placement.height, angle: placement.angle, flipX: placement.flipX, flipY: placement.flipY },
    axisAlignSheetTransform: { from: placement.from, to: placement.to },
    anchorType: placement.anchorType,
  }
}

const MIME: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' }

function base64(bytes: Uint8Array): string {
  let binary = ''
  const chunk = 0x8000
  for (let i = 0; i < bytes.length; i += chunk) binary += String.fromCharCode(...bytes.subarray(i, i + chunk))
  return btoa(binary)
}

function unbase64(value: string): Uint8Array {
  const binary = atob(value)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

/** Hooks for other part modules (charts) that live in drawing parts. */
export interface FrameImport {
  ctx: ImportContext
  sheet: ImportSheet
  drawingPath: string
  frame: Element
  placement: Placement
  name: string
}
type FrameImporter = (input: FrameImport) => Promise<UniverDrawing | null>
let chartImporter: FrameImporter | null = null
export function setChartImporter(importer: FrameImporter): void {
  chartImporter = importer
}

/** Hook for slicers (slicers.ts): a graphic frame holding `sle:slicer`. */
let slicerImporter: FrameImporter | null = null
export function setSlicerImporter(importer: FrameImporter): void {
  slicerImporter = importer
}

/** Hook for shapes, connectors, groups and linked (camera) pictures (shapes.ts). */
export interface ShapeImport {
  ctx: ImportContext
  sheet: ImportSheet
  drawingPath: string
  anchor: Element
  object: Element
  geometry: SheetGeometry
  name: string
}
type ShapeImporter = (input: ShapeImport) => Promise<UniverDrawing[]>
let shapeImporter: ShapeImporter | null = null
export function setShapeImporter(importer: ShapeImporter): void {
  shapeImporter = importer
}

export async function importDrawings(ctx: ImportContext): Promise<void> {
  const out: DrawingResource = {}
  let n = 0
  for (const sheet of ctx.sheets) {
    const drawingEl = child(sheet.doc?.documentElement, 'drawing')
    const rel = await ctx.pkg.rel(sheet.path, attrNS(drawingEl, NS.r, 'id'))
    const doc = rel ? await ctx.pkg.xml(rel.target) : null
    if (!rel || !doc) continue
    const geometry = new SheetGeometry(sheet.data)
    const entry = { data: {} as Record<string, UniverDrawing>, order: [] as string[] }
    const add = (drawing: UniverDrawing) => {
      entry.data[drawing.drawingId] = drawing
      entry.order.push(drawing.drawingId)
    }
    for (const anchor of children(doc.documentElement)) {
      if (!['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'].includes(anchor.localName)) continue
      // Objects written for newer Excel versions come wrapped in mc:AlternateContent; read the first choice.
      const objects = children(anchor).filter((el) => !['from', 'to', 'ext', 'pos', 'clientData'].includes(el.localName))
      const object = objects[0]?.localName === 'AlternateContent' ? children(child(objects[0], 'Choice') ?? child(objects[0], 'Fallback'))[0] : objects[0]
      if (!object) continue
      const name = attr(descendants(object, 'cNvPr')[0], 'name') ?? object.localName
      const alt = altTextIn(object)
      const withAlt = (drawing: UniverDrawing): UniverDrawing => ({ ...alt, ...drawing })
      const camera = object.localName === 'pic' && descendants(object, 'cameraTool').length > 0
      if (shapeImporter && (camera || object.localName === 'sp' || object.localName === 'cxnSp' || object.localName === 'grpSp')) {
        // Shapes read their own alt text (a group's members each have theirs).
        for (const drawing of await shapeImporter({ ctx, sheet, drawingPath: rel.target, anchor, object, geometry, name })) add(drawing)
      } else if (object.localName === 'pic') {
        const placement = placementOf(anchor, geometry, path(object, 'spPr', 'xfrm'))
        const blip = descendants(object, 'blip')[0]
        const image = await ctx.pkg.rel(rel.target, attrNS(blip, NS.r, 'embed'))
        if (attrNS(blip, NS.r, 'link')) ctx.report.dropped(PART, `Picture "${name}" is linked to a file outside the workbook and was left out`)
        if (!placement || !image || image.external) continue
        const bytes = await ctx.pkg.bytes(image.target)
        const ext = image.target.split('.').pop()?.toLowerCase() ?? 'png'
        if (!bytes) continue
        if (ext === 'emf' || ext === 'wmf' || ext === 'tif' || ext === 'tiff') {
          ctx.report.dropped(PART, `Picture "${name}" is in ${ext.toUpperCase()} format, which browsers cannot show`)
          continue
        }
        if (child(child(object, 'blipFill'), 'srcRect')) ctx.report.approximated(PART, `Picture "${name}" is cropped in Excel; it is shown uncropped`)
        add({
          subUnitId: sheet.id,
          drawingId: `img-x${++n}`,
          drawingType: DRAWING_TYPE_IMAGE,
          imageSourceType: 'URL',
          source: `data:${MIME[ext] ?? 'image/png'};base64,${base64(bytes)}`,
          title: name,
          description: '',
          ...alt,
          ...drawingPosition(placement),
        })
      } else if (object.localName === 'graphicFrame') {
        const placement = placementOf(anchor, geometry, child(object, 'xfrm'))
        const data = descendants(object, 'graphicData')[0]
        const uri = attr(data, 'uri') ?? ''
        if (!placement) continue
        if (/slicer|timeslicer/.test(uri) && slicerImporter) {
          const slicer = await slicerImporter({ ctx, sheet, drawingPath: rel.target, frame: object, placement, name })
          if (slicer) add(withAlt(slicer))
        } else if (/chart/.test(uri) && chartImporter) {
          const chart = await chartImporter({ ctx, sheet, drawingPath: rel.target, frame: object, placement, name })
          if (chart) add(withAlt(chart))
        } else if (/chart/.test(uri)) {
          ctx.report.dropped('Charts', `Chart "${name}" on ${sheet.name} was left out`)
        } else if (/diagram/.test(uri)) {
          ctx.report.dropped('Shapes', `SmartArt "${name}" on ${sheet.name} was left out`)
        } else {
          ctx.report.dropped('Shapes', `Object "${name}" on ${sheet.name} was left out`)
        }
      } else if (object.localName === 'sp' || object.localName === 'cxnSp') {
        const label = children(child(object, 'txBody'), 'p').length ? 'Text box' : object.localName === 'cxnSp' ? 'Connector' : 'Shape'
        ctx.report.dropped('Shapes', `${label} "${name}" on ${sheet.name} was left out (shapes are not supported)`)
      } else if (object.localName === 'grpSp') {
        ctx.report.dropped('Shapes', `Group "${name}" on ${sheet.name} was left out (grouped shapes are not supported)`)
      } else {
        ctx.report.dropped('Shapes', `Object "${name}" on ${sheet.name} was left out`)
      }
    }
    if (entry.order.length) out[sheet.id] = entry
  }
  // Excel's "Place in Cell" pictures are rich values referenced by a cell's vm attribute.
  if (ctx.pkg.paths().some((p) => /^xl\/richData\/.*richvalue/i.test(p))) {
    const cells = ctx.sheets.reduce((count, sheet) => count + descendants(sheet.doc?.documentElement, 'c').filter((c) => c.hasAttribute('vm')).length, 0)
    if (cells) ctx.report.dropped(PART, `${cells} picture(s) placed in cells (Excel's "Place in Cell" or IMAGE()) were left out; the cells show their fallback value`)
  }
  // Form controls live outside the drawing part (controls.ts reads them when installed).
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!shapeImporter && descendants(root, 'control').length) ctx.report.dropped('Shapes', `Form or ActiveX controls on ${sheet.name} were left out`)
    if (descendants(root, 'oleObject').length) ctx.report.dropped('Shapes', `Embedded OLE objects on ${sheet.name} were left out`)
  }
  if (Object.keys(out).length) ctx.resources[DRAWING_RESOURCE] = out
}

// ------------------------------------------------------------------ export

/** An object to place in a sheet's drawing part: its anchor contents are built by the owner. */
export interface AnchorOut {
  placement: Pick<Placement, 'anchorType' | 'from' | 'to' | 'left' | 'top' | 'width' | 'height'>
  /** The object element (xdr:pic, xdr:graphicFrame), given the drawing part path and a shape id. */
  build: (drawingPath: string, shapeId: number) => Promise<string>
}

/** Placement of a stored Univer drawing, in the exported sheet's geometry. */
export function placementForExport(drawing: UniverDrawing, geometry: SheetGeometry): AnchorOut['placement'] {
  const t = drawing.transform ?? {}
  const width = Math.max(1, Math.round(t.width ?? 100))
  const height = Math.max(1, Math.round(t.height ?? 100))
  const axis = drawing.axisAlignSheetTransform
  const left = t.left ?? ROW_HEADER_PX
  const top = t.top ?? COLUMN_HEADER_PX
  const from = axis?.from ?? geometry.marker(Math.max(0, left - ROW_HEADER_PX), Math.max(0, top - COLUMN_HEADER_PX))
  const start = geometry.point(from)
  const to = drawing.anchorType === '1' && axis?.to ? axis.to : geometry.marker(start.x + width, start.y + height)
  return { anchorType: drawing.anchorType ?? '0', from, to, left, top, width, height }
}

export function markerOut(tag: string, marker: Marker): string {
  return xml(`xdr:${tag}`, {},
    `<xdr:col>${marker.column}</xdr:col>`, `<xdr:colOff>${Math.round(marker.columnOffset * EMU_PER_PX)}</xdr:colOff>`,
    `<xdr:row>${marker.row}</xdr:row>`, `<xdr:rowOff>${Math.round(marker.rowOffset * EMU_PER_PX)}</xdr:rowOff>`)
}

export function anchorOut(placement: AnchorOut['placement'], object: string): string {
  if (placement.anchorType === '2') {
    return xml('xdr:absoluteAnchor', {},
      xml('xdr:pos', { x: Math.round((placement.left - ROW_HEADER_PX) * EMU_PER_PX), y: Math.round((placement.top - COLUMN_HEADER_PX) * EMU_PER_PX) }),
      xml('xdr:ext', { cx: Math.round(placement.width * EMU_PER_PX), cy: Math.round(placement.height * EMU_PER_PX) }),
      object, xml('xdr:clientData'))
  }
  return xml('xdr:twoCellAnchor', { editAs: placement.anchorType === '1' ? undefined : 'oneCell' },
    markerOut('from', placement.from), markerOut('to', placement.to), object, xml('xdr:clientData'))
}

const EXTENSION: Record<string, string> = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg' }

function imageAnchor(ctx: ExportContext, sheet: ExportSheet, drawing: UniverDrawing, geometry: SheetGeometry): AnchorOut | null {
  const source = drawing.source ?? ''
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(source)
  if (!m) {
    ctx.report.dropped(PART, `A picture on ${sheet.name} that links to a web address was left out (only embedded pictures can be exported)`)
    return null
  }
  const ext = EXTENSION[m[1]]
  if (!ext) {
    ctx.report.dropped(PART, `A ${m[1]} picture on ${sheet.name} was left out (Excel cannot show that format)`)
    return null
  }
  const bytes = m[2] ? unbase64(m[3]) : new TextEncoder().encode(decodeURIComponent(m[3]))
  const placement = placementForExport(drawing, geometry)
  if (drawing.transform?.angle) ctx.report.approximated(PART, 'Rotated pictures were exported without rotation')
  const name = typeof drawing.title === 'string' && drawing.title ? drawing.title : `Picture ${drawing.drawingId}`
  return {
    placement,
    build: async (drawingPath, shapeId) => {
      const mediaPath = ctx.pkg.freePath((n) => `xl/media/image${n}.${ext}`)
      ctx.pkg.setBytes(mediaPath, bytes)
      await ctx.pkg.addDefault(ext, m[1])
      const id = await ctx.pkg.addRel(drawingPath, REL.image, mediaPath)
      return xml('xdr:pic', {},
        xml('xdr:nvPicPr', {}, cNvPrXml(shapeId, name, drawing), xml('xdr:cNvPicPr', {}, xml('a:picLocks', { noChangeAspect: 1 }))),
        xml('xdr:blipFill', {}, xml('a:blip', { 'r:embed': id }), xml('a:stretch', {}, xml('a:fillRect'))),
        xml('xdr:spPr', {}, xml('a:xfrm', {}, xml('a:off', { x: 0, y: 0 }), xml('a:ext', { cx: Math.round(placement.width * EMU_PER_PX), cy: Math.round(placement.height * EMU_PER_PX) })), xml('a:prstGeom', { prst: 'rect' }, xml('a:avLst'))))
    },
  }
}

type AnchorExporter = (ctx: ExportContext, sheet: ExportSheet, drawing: UniverDrawing, geometry: SheetGeometry) => AnchorOut | null
let chartExporter: AnchorExporter | null = null
export function setChartExporter(exporter: AnchorExporter): void {
  chartExporter = exporter
}

/** Slicers (slicers.ts). Returns null (and reports) for slicers Excel cannot receive. */
let slicerExporter: AnchorExporter | null = null
export function setSlicerExporter(exporter: AnchorExporter): void {
  slicerExporter = exporter
}

/** Shapes and linked pictures (shapes.ts). Returns null for objects written elsewhere (form controls). */
let objectExporter: AnchorExporter | null = null
export function setObjectExporter(exporter: AnchorExporter): void {
  objectExporter = exporter
}

export async function exportDrawings(ctx: ExportContext): Promise<void> {
  const stored = ctx.resources[DRAWING_RESOURCE] as DrawingResource | undefined
  if (!stored) return
  for (const sheet of ctx.sheets) {
    const entry = stored[sheet.id]
    if (!entry?.data) continue
    const geometry = new SheetGeometry(sheet.data)
    const ids = [...new Set([...(entry.order ?? []), ...Object.keys(entry.data)])]
    const anchors: AnchorOut[] = []
    for (const id of ids) {
      const drawing = entry.data[id]
      if (!drawing) continue
      if (drawing.drawingType === DRAWING_TYPE_IMAGE) {
        const anchor = imageAnchor(ctx, sheet, drawing, geometry)
        if (anchor) anchors.push(anchor)
      } else if (drawing.drawingType === DRAWING_TYPE_DOM && drawing.componentKey === 'sheet-chart') {
        const anchor = chartExporter?.(ctx, sheet, drawing, geometry)
        if (anchor) anchors.push(anchor)
        else if (!chartExporter) ctx.report.dropped('Charts', `A chart on ${sheet.name} was left out`)
      } else if (drawing.componentKey === 'sheet-object' && objectExporter) {
        const anchor = objectExporter(ctx, sheet, drawing, geometry)
        if (anchor) anchors.push(anchor)
      } else if (drawing.componentKey === 'sheet-slicer' || /slicer|timeline/i.test(String(drawing.componentKey ?? ''))) {
        // Table slicers become Excel slicers (slicers.ts); the exporter reports the others.
        const anchor = slicerExporter?.(ctx, sheet, drawing, geometry)
        if (anchor) anchors.push(anchor)
        else if (!slicerExporter) ctx.report.dropped('Slicers', `A slicer or timeline on ${sheet.name} has no Excel equivalent in this export and was left out`)
      } else {
        ctx.report.dropped('Shapes', `A floating object on ${sheet.name} was left out`)
      }
    }
    if (!anchors.length) continue
    const drawingPath = ctx.pkg.freePath((n) => `xl/drawings/drawing${n}.xml`)
    const body: string[] = []
    // Two shape ids per object (a chartEx chart's fallback shape uses the second), so ids are unique in the drawing.
    for (const [i, anchor] of anchors.entries()) body.push(anchorOut(anchor.placement, await anchor.build(drawingPath, 2 + i * 2)))
    ctx.pkg.setText(drawingPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:c="${NS.c}" xmlns:mc="${NS.mc}">${body.join('')}</xdr:wsDr>`)
    await ctx.pkg.addOverride(drawingPath, CONTENT_TYPE.drawing)
    const rid = await ctx.pkg.addRel(sheet.path, REL.drawing, drawingPath)
    const [el] = fragment(sheet.doc, `<drawing r:id="${rid}"/>`, { r: NS.r })
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
  }
}
