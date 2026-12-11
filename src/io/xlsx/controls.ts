import { type ControlKind, type ControlSpec, CONTROL_LABELS, OBJECT_COMPONENT_KEY, readObject } from '../../objects/model'
import { optionGroups, placedObjects } from '../../objects/groups'
import type { ExportContext, ExportSheet, ImportContext, ImportSheet } from './context'
import {
  DRAWING_RESOURCE, type DrawingResource, DRAWING_TYPE_DOM, drawingPosition, EMU_PER_PX, type Marker, markerOut, type Placement, placementForExport,
  SheetGeometry, type UniverDrawing,
} from './drawings'
import { CONTENT_TYPE, REL } from './package'
import { attr, attrNS, child, children, descendants, fragment, insertOrdered, NS, parseXml, text, WORKSHEET_ORDER, xml, escapeXml } from './xml'

/**
 * Form controls (Excel's Developer > Insert > Form Controls), both ways.
 *
 * Excel 2010+ writes each control three times, and this module does the same:
 *  - a legacy VML shape (`x:ClientData ObjectType="Checkbox"`...) in the sheet's
 *    VML drawing, which it shares with notes (comments.ts writes that part first;
 *    controls are appended to it, ids continuing in the sheet's 1024-id block);
 *  - `xl/ctrlProps/ctrlPropN.xml` (`formControlPr`: linked cell, input range,
 *    limits, state), listed in the sheet's `<controls>` inside
 *    `mc:AlternateContent Requires="x14"`, with the anchor;
 *  - an `a14:compatExt` shape in the drawing part pointing at the VML shape id.
 * Import reads `<controls>` + ctrlProps when present, else the VML alone
 * (Excel 2007 files), and takes captions from the VML text.
 */

const PART = 'Form controls'
const ROW_HEADER_PX = 46
const COLUMN_HEADER_PX = 20
const PX_PER_PT = 4 / 3
const CTRL_PROP_TYPE = 'application/vnd.ms-excel.controlproperties+xml'
const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const COMPAT_URI = '{63B3BB69-23CF-44E3-9099-C40C66FF867C}'

/** Kind here <-> `formControlPr objectType` <-> VML `ObjectType`. */
const TYPES: Record<ControlKind, { prop: string; vml: string }> = {
  button: { prop: 'Button', vml: 'Button' },
  checkbox: { prop: 'CheckBox', vml: 'Checkbox' },
  dropdown: { prop: 'Drop', vml: 'Drop' },
  listbox: { prop: 'List', vml: 'List' },
  scrollbar: { prop: 'Scroll', vml: 'Scroll' },
  spinner: { prop: 'Spin', vml: 'Spin' },
  option: { prop: 'Radio', vml: 'Radio' },
  groupbox: { prop: 'GBox', vml: 'GBox' },
  label: { prop: 'Label', vml: 'Label' },
}
const KIND_OF_PROP = new Map(Object.entries(TYPES).map(([kind, t]) => [t.prop.toLowerCase(), kind as ControlKind]))
const KIND_OF_VML = new Map(Object.entries(TYPES).map(([kind, t]) => [t.vml.toLowerCase(), kind as ControlKind]))

const absolute = (ref: string | undefined) => ref?.replace(/^=/, '')

// ------------------------------------------------------------------ import

interface VmlControl {
  kind: ControlKind
  id: number
  text: string
  data: Element
  anchor: number[] | null
  hidden: boolean
}

function vmlControls(source: string | null): Map<number, VmlControl> {
  const out = new Map<number, VmlControl>()
  if (!source) return out
  const doc = parseXml(source.replace(/<br>/g, '<br/>'))
  for (const shape of descendants(doc, 'shape')) {
    const data = child(shape, 'ClientData')
    const kind = KIND_OF_VML.get((attr(data, 'ObjectType') ?? '').toLowerCase())
    const id = Number(/_x0000_s(\d+)/.exec(attr(shape, 'id') ?? attr(shape, 'o:spid') ?? '')?.[1])
    if (!data || !kind || !id) continue
    const anchor = text(child(data, 'Anchor')).split(',').map((n) => Number(n.trim()))
    out.set(id, {
      kind,
      id,
      text: text(child(shape, 'textbox')).replace(/\s+$/, '').replace(/^\s+/, ''),
      data,
      anchor: anchor.length === 8 && anchor.every(Number.isFinite) ? anchor : null,
      hidden: /visibility:\s*hidden/.test(attr(shape, 'style') ?? ''),
    })
  }
  return out
}

function markerOf(el: Element | null): Marker | null {
  if (!el) return null
  const n = (name: string) => Number(text(child(el, name))) || 0
  return { column: n('col'), columnOffset: Math.round(n('colOff') / EMU_PER_PX), row: n('row'), rowOffset: Math.round(n('rowOff') / EMU_PER_PX) }
}

function placementFrom(from: Marker, to: Marker, geometry: SheetGeometry, anchorType: Placement['anchorType']): Placement {
  const a = geometry.point(from)
  const b = geometry.point(to)
  return {
    anchorType,
    from,
    to,
    left: Math.round(a.x + ROW_HEADER_PX),
    top: Math.round(a.y + COLUMN_HEADER_PX),
    width: Math.max(4, Math.round(b.x - a.x)),
    height: Math.max(4, Math.round(b.y - a.y)),
    angle: 0,
    flipX: false,
    flipY: false,
  }
}

/** A control spec from ctrlProp attributes (`prop`) and/or VML ClientData (`vml`). */
export function readControl(kind: ControlKind, name: string, label: string, prop: Element | null, vml: Element | null, macro: string | null): ControlSpec {
  const vmlText = (tag: string) => {
    const el = child(vml, tag)
    return el ? text(el).trim() : null
  }
  const num = (propName: string, vmlName: string): number | undefined => {
    const value = attr(prop, propName) ?? vmlText(vmlName)
    return value !== null && value !== '' && Number.isFinite(Number(value)) ? Number(value) : undefined
  }
  const spec: ControlSpec = { type: 'control', kind, name, label }
  const link = attr(prop, 'fmlaLink') ?? vmlText('FmlaLink')
  const range = attr(prop, 'fmlaRange') ?? vmlText('FmlaRange')
  if (link) spec.linkedCell = link
  if (range) spec.inputRange = range
  const checked = attr(prop, 'checked') ?? vmlText('Checked')
  if (kind === 'checkbox' || kind === 'option') {
    spec.checked = checked === 'Checked' || checked === '1' ? 'checked' : checked === 'Mixed' || checked === '2' ? 'mixed' : 'unchecked'
  }
  if (kind === 'scrollbar' || kind === 'spinner') {
    spec.value = num('val', 'Val') ?? 0
    spec.min = num('min', 'Min') ?? 0
    spec.max = num('max', 'Max') ?? 100
    spec.step = num('inc', 'Inc') ?? 1
    if (kind === 'scrollbar') spec.page = num('page', 'Page') ?? 10
    const horiz = attr(prop, 'horiz') ?? (child(vml, 'Horiz') ? '1' : null)
    if (kind === 'scrollbar') spec.horizontal = horiz === '1' || horiz === 'true'
  }
  if (kind === 'dropdown' || kind === 'listbox') {
    spec.value = num('sel', 'Sel') ?? 0
    if (kind === 'dropdown') spec.dropLines = num('dropLines', 'DropLines') ?? 8
  }
  const threeD = attr(prop, 'noThreeD') ?? (child(vml, 'NoThreeD') ? '1' : null)
  if (kind !== 'button' && kind !== 'label' && kind !== 'groupbox' && threeD !== '1' && threeD !== 'true') spec.threeD = true
  const fmlaMacro = macro ?? vmlText('FmlaMacro')
  if (fmlaMacro) spec.macro = fmlaMacro
  return readObject(spec) as ControlSpec
}

export async function importControls(ctx: ImportContext): Promise<void> {
  const resource = (ctx.resources[DRAWING_RESOURCE] as DrawingResource | undefined) ?? {}
  let n = 0
  let added = 0
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    const legacy = child(root, 'legacyDrawing')
    const vmlRel = await ctx.pkg.rel(sheet.path, attrNS(legacy, NS.r, 'id'))
    const vml = vmlControls(vmlRel ? await ctx.pkg.text(vmlRel.target) : null)
    const controls = descendants(root, 'control')
    if (!vml.size && !controls.length) continue
    const geometry = new SheetGeometry(sheet.data)
    const entry = resource[sheet.id] ?? { data: {}, order: [] }
    const seen = new Set<number>()
    const add = (spec: ControlSpec, placement: Placement) => {
      const drawing: UniverDrawing = {
        subUnitId: sheet.id,
        drawingId: `control-x${++n}`,
        drawingType: DRAWING_TYPE_DOM,
        componentKey: OBJECT_COMPONENT_KEY,
        data: { object: spec },
        allowTransform: true,
        ...drawingPosition(placement),
      }
      entry.data[drawing.drawingId] = drawing
      entry.order.push(drawing.drawingId)
      added++
    }
    let activeX = 0
    for (const control of controls) {
      const shapeId = Number(attr(control, 'shapeId'))
      const rel = await ctx.pkg.rel(sheet.path, attrNS(control, NS.r, 'id'))
      if (!rel || rel.type !== REL.ctrlProp) {
        activeX++
        if (shapeId) seen.add(shapeId)
        continue
      }
      const prop = (await ctx.pkg.xml(rel.target))?.documentElement ?? null
      const kind = KIND_OF_PROP.get((attr(prop, 'objectType') ?? '').toLowerCase())
      const fromVml = vml.get(shapeId)
      if (!kind) {
        ctx.report.dropped(PART, `Control "${attr(control, 'name') ?? shapeId}" on ${sheet.name} (${attr(prop, 'objectType') ?? 'unknown type'}) was left out`)
        seen.add(shapeId)
        continue
      }
      const controlPr = child(control, 'controlPr')
      const anchorEl = child(controlPr, 'anchor')
      const from = markerOf(child(anchorEl, 'from'))
      const to = markerOf(child(anchorEl, 'to'))
      let placement: Placement | null = null
      const anchorType: Placement['anchorType'] = attr(anchorEl, 'sizeWithCells') === '1' ? '1' : attr(anchorEl, 'moveWithCells') === '1' ? '0' : '2'
      if (from && to) placement = placementFrom(from, to, geometry, anchorType)
      else if (fromVml?.anchor) placement = vmlPlacement(fromVml.anchor, geometry, anchorType)
      if (!placement) continue
      const name = attr(control, 'name') ?? CONTROL_LABELS[kind]
      const label = fromVml?.text ?? (kind === 'button' || kind === 'checkbox' || kind === 'option' || kind === 'groupbox' || kind === 'label' ? name : '')
      add(readControl(kind, name, label, prop, fromVml?.data ?? null, attr(controlPr, 'macro')), placement)
      seen.add(shapeId)
    }
    // Controls only in the VML (files from Excel 2007, or written by other programs).
    for (const shape of vml.values()) {
      if (seen.has(shape.id) || !shape.anchor) continue
      const name = `${CONTROL_LABELS[shape.kind]} ${shape.id - 1024 * Math.floor(shape.id / 1024)}`
      const anchorType: Placement['anchorType'] = child(shape.data, 'SizeWithCells') ? '1' : child(shape.data, 'MoveWithCells') ? '0' : '0'
      add(readControl(shape.kind, name, shape.text, null, shape.data, null), vmlPlacement(shape.anchor, geometry, anchorType))
    }
    if (activeX) ctx.report.dropped(PART, `${activeX} ActiveX control(s) on ${sheet.name} were left out (only form controls are supported)`)
    if (entry.order.length) resource[sheet.id] = entry
  }
  if (added) ctx.resources[DRAWING_RESOURCE] = resource
}

function vmlPlacement(anchor: number[], geometry: SheetGeometry, anchorType: Placement['anchorType']): Placement {
  const [c1, dx1, r1, dy1, c2, dx2, r2, dy2] = anchor
  return placementFrom({ column: c1, columnOffset: dx1, row: r1, rowOffset: dy1 }, { column: c2, columnOffset: dx2, row: r2, rowOffset: dy2 }, geometry, anchorType)
}

// ------------------------------------------------------------------ export

interface Out {
  spec: ControlSpec
  drawing: UniverDrawing
  placement: ReturnType<typeof placementForExport>
  shapeId: number
  firstButton: boolean
  link?: string
}

/** formControlPr attributes for a control. */
export function ctrlPropXml(spec: ControlSpec, options: { firstButton?: boolean; link?: string } = {}): string {
  const k = spec.kind
  const flat = spec.threeD ? undefined : 1
  const link = absolute(options.link ?? spec.linkedCell)
  const attrs: Record<string, string | number | undefined> = { xmlns: NS.x14, objectType: TYPES[k].prop }
  switch (k) {
    case 'checkbox':
      Object.assign(attrs, { checked: spec.checked === 'checked' ? 'Checked' : spec.checked === 'mixed' ? 'Mixed' : undefined, fmlaLink: link, lockText: 1, noThreeD: flat })
      break
    case 'option':
      Object.assign(attrs, { checked: spec.checked === 'checked' ? 'Checked' : undefined, firstButton: options.firstButton ? 1 : undefined, fmlaLink: link, lockText: 1, noThreeD: flat })
      break
    case 'dropdown':
      Object.assign(attrs, { dropLines: spec.dropLines ?? 8, dropStyle: 'combo', dx: 16, fmlaLink: link, fmlaRange: absolute(spec.inputRange), noThreeD: flat, sel: spec.value || undefined, val: 0 })
      break
    case 'listbox':
      Object.assign(attrs, { dx: 16, fmlaLink: link, fmlaRange: absolute(spec.inputRange), noThreeD: flat, sel: spec.value || undefined, val: 0 })
      break
    case 'scrollbar':
      Object.assign(attrs, { dx: 16, fmlaLink: link, horiz: spec.horizontal ? 1 : undefined, inc: spec.step && spec.step !== 1 ? spec.step : undefined, max: spec.max ?? 100, min: spec.min ?? 0, page: spec.page ?? 10, val: spec.value ?? 0 })
      break
    case 'spinner':
      Object.assign(attrs, { dx: 16, fmlaLink: link, inc: spec.step && spec.step !== 1 ? spec.step : undefined, max: spec.max ?? 100, min: spec.min ?? 0, page: 10, val: spec.value ?? 0 })
      break
    case 'groupbox':
      Object.assign(attrs, { noThreeD: 1 })
      break
    default:
      Object.assign(attrs, { lockText: 1 })
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml('formControlPr', attrs)}`
}

const anchorList = (p: Out['placement']) => [p.from.column, p.from.columnOffset, p.from.row, p.from.rowOffset, p.to.column, p.to.columnOffset, p.to.row, p.to.rowOffset].map(Math.round).join(', ')

/** The VML shape Excel writes for a control. */
export function vmlControlShape(out: Pick<Out, 'spec' | 'placement' | 'shapeId' | 'firstButton' | 'link'>, z: number): string {
  const { spec, placement: p, shapeId } = out
  const k = spec.kind
  const pt = (px: number) => `${(Math.round(px * 0.75 * 100) / 100).toString()}pt`
  const style = `position:absolute;margin-left:${pt(p.left - ROW_HEADER_PX)};margin-top:${pt(p.top - COLUMN_HEADER_PX)};width:${pt(p.width)};height:${pt(p.height)};z-index:${z}${k === 'checkbox' || k === 'option' ? ';mso-wrap-style:tight' : ''}`
  const look = k === 'button'
    ? 'fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto"'
    : k === 'groupbox' ? 'filled="f" fillcolor="window [65]" stroked="f" strokecolor="windowText [64]" o:insetmode="auto"'
      : 'stroked="f" strokecolor="windowText [64]" o:insetmode="auto"' + (k === 'checkbox' || k === 'option' || k === 'label' ? ' filled="f" fillcolor="window [65]"' : '')
  const caption = k === 'button' || k === 'checkbox' || k === 'option' || k === 'groupbox' || k === 'label'
  const textbox = caption
    ? `<v:textbox style="mso-direction-alt:auto"${k === 'button' ? ' o:singleclick="f"' : ''}><div style="text-align:${k === 'button' ? 'center' : 'left'}"><font face="Segoe UI" size="160" color="auto">${escapeXml(spec.label)}</font></div></v:textbox>`
    : ''
  const link = absolute(out.link ?? spec.linkedCell)
  const data: string[] = []
  const add = (tag: string, value?: string | number | null) => data.push(value === undefined ? `<x:${tag}/>` : value === null ? '' : `<x:${tag}>${escapeXml(String(value))}</x:${tag}>`)
  if (p.anchorType !== '2') add('MoveWithCells')
  if (p.anchorType === '1') add('SizeWithCells')
  add('Anchor', anchorList(p))
  if (k === 'button' || k === 'dropdown' || k === 'listbox') add('PrintObject', 'False')
  add('AutoFill', 'False')
  if (caption && k !== 'groupbox') add('AutoLine', 'False')
  if (k === 'button') {
    if (spec.macro) add('FmlaMacro', spec.macro)
    add('TextHAlign', 'Center')
    add('TextVAlign', 'Center')
  }
  if (k === 'checkbox' || k === 'option' || k === 'label') add('TextVAlign', 'Center')
  if (link && k !== 'button' && k !== 'groupbox' && k !== 'label') add('FmlaLink', link)
  if (k === 'checkbox' || k === 'option') {
    if (spec.checked === 'checked') add('Checked', 1)
    if (spec.checked === 'mixed') add('Checked', 2)
    if (k === 'option' && out.firstButton) add('FirstButton')
  }
  if (k === 'dropdown' || k === 'listbox') {
    if (spec.inputRange) add('FmlaRange', absolute(spec.inputRange))
    add('Sel', spec.value ?? 0)
    if (k === 'listbox') add('SelType', 'Single')
    if (k === 'dropdown') {
      add('LCT', 'Normal')
      add('DropStyle', 'Combo')
      add('DropLines', spec.dropLines ?? 8)
    }
  }
  if (k === 'scrollbar' || k === 'spinner') {
    add('Val', spec.value ?? 0)
    add('Min', spec.min ?? 0)
    add('Max', spec.max ?? 100)
    add('Inc', spec.step ?? 1)
    add('Page', k === 'scrollbar' ? spec.page ?? 10 : 10)
    if (k === 'scrollbar' && spec.horizontal) add('Horiz')
    add('Dx', 16)
  }
  if (!spec.threeD && k !== 'button' && k !== 'label') add('NoThreeD')
  return `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t201" style="${style}" ${look}>`
    + (k === 'button' ? '<v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>' : '')
    + '<o:lock v:ext="edit" rotation="t"/>'
    + textbox
    + `<x:ClientData ObjectType="${TYPES[k].vml}">${data.join('')}</x:ClientData></v:shape>`
}

const SHAPETYPE_201 = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>'

/** The control's shape in the drawing part, as Excel 2010+ writes it (hidden, pointing at the VML shape). */
function drawingAnchor(out: Out): string {
  const { spec, placement: p, shapeId } = out
  const caption = spec.kind === 'button' || spec.kind === 'checkbox' || spec.kind === 'option' || spec.kind === 'groupbox' || spec.kind === 'label'
  const body = caption
    ? xml('xdr:txBody', {}, xml('a:bodyPr', { vertOverflow: 'clip', wrap: 'square', lIns: 27432, tIns: 18288, rIns: spec.kind === 'button' ? 27432 : 0, bIns: 18288, anchor: spec.kind === 'groupbox' ? 't' : 'ctr', upright: 1 }), xml('a:lstStyle'),
      xml('a:p', {}, xml('a:pPr', { algn: spec.kind === 'button' ? 'ctr' : 'l', rtl: 0 }, xml('a:defRPr', { sz: 1000 })),
        xml('a:r', {}, xml('a:rPr', { lang: 'en-US', sz: 800, b: 0, i: 0, u: 'none', strike: 'noStrike', baseline: 0 }, xml('a:solidFill', {}, xml('a:srgbClr', { val: '000000' })), xml('a:latin', { typeface: 'Segoe UI' }), xml('a:cs', { typeface: 'Segoe UI' })), xml('a:t', {}, escapeXml(spec.label)))))
    : ''
  const sp = xml('xdr:sp', { macro: '', textlink: '' },
    xml('xdr:nvSpPr', {}, xml('xdr:cNvPr', { id: shapeId, name: spec.name, hidden: 1 }, xml('a:extLst', {}, xml('a:ext', { uri: COMPAT_URI }, xml('a14:compatExt', { spid: `_x0000_s${shapeId}` })))), xml('xdr:cNvSpPr')),
    xml('xdr:spPr', { bwMode: 'auto' },
      xml('a:xfrm', {}, xml('a:off', { x: Math.round((p.left - ROW_HEADER_PX) * EMU_PER_PX), y: Math.round((p.top - COLUMN_HEADER_PX) * EMU_PER_PX) }), xml('a:ext', { cx: Math.round(p.width * EMU_PER_PX), cy: Math.round(p.height * EMU_PER_PX) })),
      xml('a:prstGeom', { prst: 'rect' }, xml('a:avLst')), xml('a:noFill'), xml('a:ln', {}, xml('a:noFill'))),
    body)
  const anchor = xml('xdr:twoCellAnchor', { editAs: p.anchorType === '1' ? undefined : p.anchorType === '2' ? 'absolute' : 'oneCell' }, markerOut('from', p.from), markerOut('to', p.to), sp, xml('xdr:clientData'))
  return `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:a14="${NS_A14}" Requires="a14">${anchor}</mc:Choice><mc:Fallback/></mc:AlternateContent>`
}

/** The sheet's `<controls>` entry for one control. */
function controlEntry(out: Out, rid: string): string {
  const p = out.placement
  const marker = (tag: string, m: Marker) => `<${tag}><xdr:col>${m.column}</xdr:col><xdr:colOff>${Math.round(m.columnOffset * EMU_PER_PX)}</xdr:colOff><xdr:row>${m.row}</xdr:row><xdr:rowOff>${Math.round(m.rowOffset * EMU_PER_PX)}</xdr:rowOff></${tag}>`
  const control = xml('control', { shapeId: out.shapeId, 'r:id': rid, name: out.spec.name },
    xml('controlPr', { defaultSize: 0, print: out.spec.kind === 'button' || out.spec.kind === 'dropdown' || out.spec.kind === 'listbox' ? 0 : undefined, autoFill: 0, autoLine: out.spec.kind === 'groupbox' || out.spec.kind === 'scrollbar' || out.spec.kind === 'spinner' || out.spec.kind === 'dropdown' || out.spec.kind === 'listbox' ? undefined : 0, autoPict: 0, macro: out.spec.kind === 'button' && out.spec.macro ? out.spec.macro : undefined },
      `<anchor${p.anchorType !== '2' ? ' moveWithCells="1"' : ''}${p.anchorType === '1' ? ' sizeWithCells="1"' : ''}>${marker('from', p.from)}${marker('to', p.to)}</anchor>`))
  return `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14">${control}</mc:Choice></mc:AlternateContent>`
}

export async function exportControls(ctx: ExportContext): Promise<void> {
  const stored = ctx.resources[DRAWING_RESOURCE] as DrawingResource | undefined
  if (!stored) return
  for (const sheet of ctx.sheets) {
    const entry = stored[sheet.id]
    if (!entry?.data) continue
    const placed = placedObjects(entry.data as Record<string, unknown>, entry.order)
    const controls = placed.filter((p) => p.spec.type === 'control')
    if (!controls.length) continue
    await writeControls(ctx, sheet, entry, controls.map((p) => p.id), optionGroups(placed))
  }
}

/** The number in an option group's linked cell on this sheet, or null. */
function linkedIndex(sheet: ExportSheet, ref: string | null | undefined): number | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(ref ?? '')
  if (!m) return null
  const column = [...m[1].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1
  const value = sheet.data.cellData?.[Number(m[2]) - 1]?.[column]?.v
  return typeof value === 'number' ? value : typeof value === 'string' && value.trim() !== '' && !Number.isNaN(Number(value)) ? Number(value) : null
}

async function writeControls(ctx: ExportContext, sheet: ExportSheet, entry: DrawingResource[string], ids: string[], groups: ReturnType<typeof optionGroups>): Promise<void> {
  const geometry = new SheetGeometry(sheet.data)
  const root = sheet.doc.documentElement

  // The VML part: the notes' one when there is one (shape ids continue in its block), else a new one.
  const legacy = child(root, 'legacyDrawing')
  const vmlRel = await ctx.pkg.rel(sheet.path, attrNS(legacy, NS.r, 'id'))
  const block = sheet.index + 1
  let vmlPath = vmlRel?.target ?? null
  let vml = vmlPath ? await ctx.pkg.text(vmlPath) : null
  const used = [...(vml ?? '').matchAll(/_x0000_s(\d+)/g)].map((m) => Number(m[1]))
  let next = Math.max(block * 1024, ...used) + 1

  const outs: Out[] = []
  for (const id of ids) {
    const drawing = entry.data[id]
    const spec = readObject((drawing?.data as { object?: unknown } | undefined)?.object)
    if (!drawing || spec?.type !== 'control') continue
    const group = spec.kind === 'option' ? groups.find((g) => g.members.includes(id)) : undefined
    if (drawing.transform?.angle) ctx.report.approximated(PART, `Control "${spec.name}" was exported without rotation (Excel cannot turn form controls)`)
    outs.push({
      spec,
      drawing,
      placement: placementForExport(drawing, geometry),
      shapeId: next++,
      firstButton: !!group && group.members[0] === id,
      // Excel takes an option group's state from the buttons' `checked`, and rewrites the linked cell from it.
      ...(group && spec.kind === 'option' && linkedIndex(sheet, group.linkedCell) === group.members.indexOf(id) + 1 ? { spec: { ...spec, checked: 'checked' as const } } : {}),
      link: group?.linkedCell ?? undefined,
    })
  }
  if (!outs.length) return
  if (next > (block + 1) * 1024) ctx.report.approximated(PART, `More than 1024 notes and controls on ${sheet.name}: some shape ids overlap the next sheet's`)

  const shapes = outs.map((out, i) => vmlControlShape(out, i + 1)).join('')
  if (vml && vmlPath) {
    const withType = vml.includes('_x0000_t201') ? vml : vml.replace(/(<\/o:shapelayout>)/, `$1${SHAPETYPE_201}`)
    vml = withType.replace(/<\/xml>\s*$/, `${shapes}</xml>`)
    ctx.pkg.setText(vmlPath, vml)
  } else {
    vmlPath = ctx.pkg.freePath((n) => `xl/drawings/vmlDrawing${n}.vml`)
    ctx.pkg.setText(vmlPath, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`
      + `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>${SHAPETYPE_201}${shapes}</xml>`)
    await ctx.pkg.addDefault('vml', CONTENT_TYPE.vml)
    const rid = await ctx.pkg.addRel(sheet.path, REL.vmlDrawing, vmlPath)
    const [el] = fragment(sheet.doc, `<legacyDrawing r:id="${rid}"/>`, { r: NS.r })
    insertOrdered(root, el, WORKSHEET_ORDER)
  }

  // ctrlProps and the sheet's <controls>.
  const entries: string[] = []
  for (const out of outs) {
    const propPath = ctx.pkg.freePath((n) => `xl/ctrlProps/ctrlProp${n}.xml`)
    ctx.pkg.setText(propPath, ctrlPropXml(out.spec, { firstButton: out.firstButton, link: out.link }))
    await ctx.pkg.addOverride(propPath, CTRL_PROP_TYPE)
    entries.push(controlEntry(out, await ctx.pkg.addRel(sheet.path, REL.ctrlProp, propPath)))
  }
  const markup = `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14"><controls>${entries.join('')}</controls></mc:Choice></mc:AlternateContent>`
  const [el] = fragment(sheet.doc, markup, { r: NS.r, xdr: NS.xdr, x14: NS.x14 })
  insertAt(root, el, 'controls')
  // Requires="x14" needs the prefix in scope where it is read; Excel declares it on the worksheet.
  if (!root.hasAttribute('xmlns:x14')) root.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:x14', NS.x14)
  if (!root.hasAttribute('xmlns:xdr')) root.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:xdr', NS.xdr)
  if (!root.hasAttribute('xmlns:mc')) root.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:mc', NS.mc)

  // The a14 shapes in the drawing part (created when the sheet has no other drawings).
  const anchors = outs.map(drawingAnchor).join('')
  const drawingEl = child(root, 'drawing')
  const drawingRel = await ctx.pkg.rel(sheet.path, attrNS(drawingEl, NS.r, 'id'))
  const existing = drawingRel ? await ctx.pkg.text(drawingRel.target) : null
  if (drawingRel && existing) {
    ctx.pkg.setText(drawingRel.target, existing.replace(/<\/xdr:wsDr>\s*$/, `${anchors}</xdr:wsDr>`))
  } else {
    const drawingPath = ctx.pkg.freePath((n) => `xl/drawings/drawing${n}.xml`)
    ctx.pkg.setText(drawingPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:mc="${NS.mc}">${anchors}</xdr:wsDr>`)
    await ctx.pkg.addOverride(drawingPath, CONTENT_TYPE.drawing)
    const rid = await ctx.pkg.addRel(sheet.path, REL.drawing, drawingPath)
    const [d] = fragment(sheet.doc, `<drawing r:id="${rid}"/>`, { r: NS.r })
    insertOrdered(root, d, WORKSHEET_ORDER)
  }
}

/** Inserts an element (an mc:AlternateContent wrapper) where `name` goes in the worksheet's schema order. */
function insertAt(root: Element, el: Element, name: string): void {
  const rank = WORKSHEET_ORDER.indexOf(name)
  const next = children(root).find((other) => WORKSHEET_ORDER.indexOf(other.localName) > rank)
  if (next) root.insertBefore(el, next)
  else root.appendChild(el)
}
