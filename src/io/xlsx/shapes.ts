import { LINE_KINDS, OBJECT_COMPONENT_KEY, type ArrowHead, type Dash, type ObjectSpec, type PictureSpec, readObject, type ShapeKind, type ShapeSpec, type ShapeText } from '../../objects/model'
import { quoteSheetName } from './context'
import type { ExportContext, ExportSheet } from './context'
import { drawingColor } from './charts-import'
import {
  altTextIn, type AnchorOut, cNvPrXml, DRAWING_TYPE_DOM, drawingPosition, EMU_PER_PX, type Marker, type Placement, placementForExport, placementOf, type SheetGeometry,
  type ShapeImport, type UniverDrawing,
} from './drawings'
import { REL } from './package'
import { attr, child, children, descendants, numAttr, path, text, xml, xmlText } from './xml'

/**
 * Shapes, text boxes, connectors and linked (camera) pictures in a sheet's
 * drawing part, both ways. In the app they are `sheet-object` floating
 * drawings (src/objects/model.ts); in the file `xdr:sp` (shapes and text
 * boxes), `xdr:cxnSp` (lines, arrows, elbow connectors), `xdr:grpSp` (groups,
 * read as their separate shapes) and `xdr:pic` with an `a14:cameraTool`
 * extension (linked pictures). Form controls are in controls.ts.
 */

const PART = 'Shapes'
const ROW_HEADER_PX = 46
const COLUMN_HEADER_PX = 20
const EMU_PER_PT = 12700
const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
// Excel compares extension URIs exactly: this is the case it writes (a lower-case "4c9e" is ignored).
const CAMERA_URI = '{84589F7E-364E-4C9E-8A38-B11213B215E9}'
/** A 1x1 white PNG: the stored image of a linked picture (Excel draws the live range). */
const PLACEHOLDER_PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg=='

// ------------------------------------------------------------------ preset names

/** Excel preset -> kind here; anything else is drawn as the nearest kind and keeps its preset name. */
const FROM_PRESET: Record<string, ShapeKind> = {
  rect: 'rect',
  roundRect: 'roundRect',
  ellipse: 'ellipse',
  triangle: 'triangle',
  rtTriangle: 'triangle',
  rightArrow: 'rightArrow',
  line: 'line',
  straightConnector1: 'arrow',
  bentConnector2: 'elbow',
  bentConnector3: 'elbow',
  bentConnector4: 'elbow',
  bentConnector5: 'elbow',
  curvedConnector3: 'line',
  wedgeRectCallout: 'callout',
  wedgeRoundRectCallout: 'callout',
  wedgeEllipseCallout: 'callout',
  star5: 'star5',
  flowChartProcess: 'rect',
  flowChartAlternateProcess: 'roundRect',
  flowChartConnector: 'ellipse',
  snip1Rect: 'rect',
  round2SameRect: 'roundRect',
}
/** Presets drawn exactly by a kind (others are approximations worth a report line). */
const EXACT = new Set(['rect', 'roundRect', 'ellipse', 'triangle', 'rightArrow', 'line', 'straightConnector1', 'bentConnector3', 'wedgeRectCallout', 'star5', 'flowChartProcess', 'flowChartConnector'])

const TO_PRESET: Record<ShapeKind, string> = {
  rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', rightArrow: 'rightArrow', line: 'line',
  arrow: 'straightConnector1', elbow: 'bentConnector3', callout: 'wedgeRectCallout', star5: 'star5', textbox: 'rect',
}

const DASH_IN: Record<string, Dash> = {
  solid: 'solid', dash: 'dash', sysDash: 'dash', dot: 'dot', sysDot: 'dot', dashDot: 'dashDot', sysDashDot: 'dashDot',
  lgDash: 'longDash', lgDashDot: 'longDash', lgDashDotDot: 'longDash', sysDashDotDot: 'dashDot',
}
const DASH_OUT: Record<Dash, string> = { solid: 'solid', dash: 'dash', dot: 'sysDot', dashDot: 'dashDot', longDash: 'lgDash' }

function headIn(el: Element | null): ArrowHead {
  const type = attr(el, 'type') ?? 'none'
  if (type === 'none') return 'none'
  if (type === 'oval' || type === 'diamond') return 'oval'
  if (type === 'arrow') return 'arrow'
  return 'triangle'
}

// ------------------------------------------------------------------ colours

/** A colour element's parent (solidFill, fillRef...) as #RRGGBB, with shade/tint/lumMod applied and alpha separately. */
function colorOf(parent: Element | null, theme: readonly string[]): { color: string; alpha: number } | null {
  if (!parent) return null
  const prst = child(parent, 'prstClr')
  let hex = prst ? ({ black: '#000000', white: '#FFFFFF', red: '#FF0000', blue: '#0000FF', green: '#008000', yellow: '#FFFF00', gray: '#808080' } as Record<string, string>)[attr(prst, 'val') ?? ''] ?? null : drawingColor(parent, theme)
  if (!hex) return null
  const colour = children(parent)[0]
  const shade = numAttr(child(colour, 'shade'), 'val')
  if (shade !== null && shade < 100000) {
    const f = shade / 100000
    hex = `#${[1, 3, 5].map((i) => Math.round(Number.parseInt(hex!.slice(i, i + 2), 16) * f).toString(16).padStart(2, '0')).join('').toUpperCase()}`
  }
  const alpha = numAttr(child(colour, 'alpha'), 'val')
  return { color: hex, alpha: alpha === null ? 1 : alpha / 100000 }
}

function hexOut(color: string): string {
  const m = /^#?([0-9a-f]{6})$/i.exec(color) ?? /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(color)
  if (!m) return '000000'
  return (m.length === 4 ? m.slice(1).map((c) => c + c).join('') : m[1]).toUpperCase()
}

// ------------------------------------------------------------------ import

interface Box { left: number; top: number; width: number; height: number }

function readText(sp: Element, kind: ShapeKind, theme: readonly string[]): ShapeText | null {
  const body = child(sp, 'txBody')
  const style = child(sp, 'style')
  const fontRefColor = colorOf(child(style, 'fontRef'), theme)?.color
  const paragraphs = children(body, 'p')
  const value = paragraphs.map((p) => descendants(p, 't').map((t) => text(t)).join('')).join('\n')
  const firstRun = descendants(body, 'rPr')[0] ?? descendants(body, 'endParaRPr')[0] ?? descendants(body, 'defRPr')[0] ?? null
  const bodyPr = child(body, 'bodyPr')
  const algn = attr(descendants(body, 'pPr')[0], 'algn')
  const anchor = attr(bodyPr, 'anchor')
  const sz = numAttr(firstRun, 'sz')
  const u = attr(firstRun, 'u')
  const fill = colorOf(child(firstRun, 'solidFill'), theme)?.color
  return {
    text: value,
    font: attr(child(firstRun, 'latin'), 'typeface')?.replace(/^\+m[nj]-lt$/, 'Calibri') ?? 'Calibri',
    size: sz ? sz / 100 : 11,
    color: fill ?? fontRefColor ?? (kind === 'textbox' ? '#000000' : '#FFFFFF'),
    bold: attr(firstRun, 'b') === '1',
    italic: attr(firstRun, 'i') === '1',
    underline: !!u && u !== 'none',
    align: algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left',
    vAlign: anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top',
  }
}

/** One xdr:sp or xdr:cxnSp as a shape spec. */
export function readShape(sp: Element, theme: readonly string[], name: string): { spec: ShapeSpec; approximate: boolean } {
  const connector = sp.localName === 'cxnSp'
  const spPr = child(sp, 'spPr')
  const geom = child(spPr, 'prstGeom')
  const prst = attr(geom, 'prst') ?? (child(spPr, 'custGeom') ? 'custom' : 'rect')
  const txBox = attr(descendants(sp, 'cNvSpPr')[0], 'txBox') === '1'
  const ln = child(spPr, 'ln')
  let kind: ShapeKind = txBox ? 'textbox' : FROM_PRESET[prst] ?? (connector ? 'line' : 'rect')
  const head = headIn(child(ln, 'headEnd'))
  const tail = headIn(child(ln, 'tailEnd'))
  if (kind === 'arrow' && head === 'none' && tail === 'none') kind = 'line'
  if (kind === 'line' && (head !== 'none' || tail !== 'none')) kind = 'arrow'
  const style = child(sp, 'style')
  const lineKind = LINE_KINDS.has(kind)

  // Fill: own fill first, then the style's fill reference (idx 0 means none).
  let fill: string | null = null
  let fillTransparency: number | undefined
  if (child(spPr, 'noFill') || lineKind) fill = null
  else {
    const own = colorOf(child(spPr, 'solidFill'), theme)
    const ref = child(style, 'fillRef')
    const fromStyle = ref && numAttr(ref, 'idx') !== 0 ? colorOf(ref, theme) : null
    const gradient = child(spPr, 'gradFill')
    const picked = own ?? (gradient ? colorOf(descendants(gradient, 'gs')[0] ?? null, theme) : null) ?? (child(spPr, 'pattFill') ? colorOf(child(child(spPr, 'pattFill'), 'fgClr'), theme) : null) ?? fromStyle
    fill = picked?.color ?? null
    if (picked && picked.alpha < 1) fillTransparency = Math.round((1 - picked.alpha) * 100) / 100
  }

  // Line.
  let line: string | null = null
  const lnRef = child(style, 'lnRef')
  if (child(ln, 'noFill')) line = null
  else line = colorOf(child(ln, 'solidFill'), theme)?.color ?? (lnRef && numAttr(lnRef, 'idx') !== 0 ? colorOf(lnRef, theme)?.color ?? null : null)
  const width = numAttr(ln, 'w')
  const refWidth = [0, 6350, 12700, 19050][Math.min(3, Math.max(0, numAttr(lnRef, 'idx') ?? 0))]
  const lineWidth = Math.round(((width ?? refWidth ?? 9525) / EMU_PER_PT) * 100) / 100

  const xfrm = child(spPr, 'xfrm')
  const adjust: Record<string, number> = {}
  for (const gd of descendants(child(geom, 'avLst'), 'gd')) {
    const m = /^val\s+(-?\d+)$/.exec(attr(gd, 'fmla') ?? '')
    if (m) adjust[attr(gd, 'name') ?? 'adj'] = Number(m[1])
  }
  const spec: ShapeSpec = {
    type: 'shape',
    kind,
    name,
    fill,
    line,
    lineWidth: line ? lineWidth : lineWidth || 0.75,
    dash: DASH_IN[attr(child(ln, 'prstDash'), 'val') ?? 'solid'] ?? 'solid',
    shadow: descendants(child(spPr, 'effectLst'), 'outerShdw').length > 0,
    flipH: attr(xfrm, 'flipH') === '1',
    flipV: attr(xfrm, 'flipV') === '1',
    text: lineKind ? null : readText(sp, kind, theme),
  }
  if (fillTransparency) spec.fillTransparency = fillTransparency
  if (lineKind) {
    spec.headEnd = head
    spec.tailEnd = tail
  }
  if (Object.keys(adjust).length && !txBox) spec.adjust = adjust
  // Keep Excel's own preset so it goes back out unchanged (custom outlines are written as rectangles).
  if (!txBox && geom && prst !== TO_PRESET[kind]) spec.preset = prst
  const macro = attr(sp, 'macro')
  if (macro) spec.macro = macro
  const clean = readObject(spec) as ShapeSpec
  return { spec: clean, approximate: !txBox && !EXACT.has(prst) }
}

function objectDrawing(sheetId: string, id: string, spec: ObjectSpec, placement: Placement): UniverDrawing {
  return {
    subUnitId: sheetId,
    drawingId: id,
    drawingType: DRAWING_TYPE_DOM,
    componentKey: OBJECT_COMPONENT_KEY,
    data: { object: spec },
    allowTransform: true,
    ...drawingPosition({ ...placement, flipX: false, flipY: false }),
  }
}

/** A box in app pixels (headers included) as a placement on the sheet. */
function placementForBox(box: Box, geometry: SheetGeometry, anchorType: Placement['anchorType'], angle: number): Placement {
  const x = Math.max(0, box.left - ROW_HEADER_PX)
  const y = Math.max(0, box.top - COLUMN_HEADER_PX)
  return {
    anchorType,
    from: geometry.marker(x, y),
    to: geometry.marker(x + box.width, y + box.height),
    left: Math.round(box.left),
    top: Math.round(box.top),
    width: Math.max(1, Math.round(box.width)),
    height: Math.max(1, Math.round(box.height)),
    angle,
    flipX: false,
    flipY: false,
  }
}

let counter = 0

/** Reads one drawing-part object handed over by drawings.ts. */
export async function importShape(input: ShapeImport): Promise<UniverDrawing[]> {
  const { ctx, sheet, anchor, object, geometry } = input
  const outer = placementOf(anchor, geometry, child(child(object, 'spPr') ?? child(object, 'grpSpPr'), 'xfrm'))
  if (!outer) return []
  // Form controls also have a shape in the drawing part (a14:compatExt); controls.ts reads them from the sheet.
  if (descendants(object, 'compatExt').length) return []
  const out: UniverDrawing[] = []
  let approximations = 0

  /** The unrotated box of an object from its xfrm, kept centred on the anchor box (Excel anchors turned shapes by their turned bounds). */
  const boxOf = (xfrm: Element | null, base: Box): Box => {
    const ext = child(xfrm, 'ext')
    const cx = numAttr(ext, 'cx')
    const cy = numAttr(ext, 'cy')
    if (!cx && !cy) return base
    const width = (cx ?? 0) / EMU_PER_PX
    const height = (cy ?? 0) / EMU_PER_PX
    const centreX = base.left + base.width / 2
    const centreY = base.top + base.height / 2
    return { left: centreX - width / 2, top: centreY - height / 2, width: Math.max(1, width), height: Math.max(1, height) }
  }

  const visit = (el: Element, box: Box, angle: number) => {
    const name = attr(descendants(el, 'cNvPr')[0], 'name') ?? el.localName
    if (el.localName === 'sp' || el.localName === 'cxnSp') {
      if (descendants(el, 'compatExt').length) return
      const { spec, approximate } = readShape(el, ctx.theme, name)
      if (approximate) approximations++
      out.push({ ...objectDrawing(sheet.id, `shape-x${++counter}`, spec, placementForBox(box, geometry, outer.anchorType, angle)), ...altTextIn(el) })
    } else if (el.localName === 'pic') {
      const camera = descendants(el, 'cameraTool')[0]
      const range = attr(camera, 'cellRange')
      if (!range) {
        ctx.report.dropped(PART, `Picture "${name}" in a group on ${sheet.name} was left out`)
        return
      }
      const spec: PictureSpec = { type: 'picture', name, formula: `=${range}`, gridlines: false, border: null }
      const lnFill = colorOf(child(child(child(el, 'spPr'), 'ln'), 'solidFill'), ctx.theme)
      if (lnFill) spec.border = lnFill.color
      out.push({ ...objectDrawing(sheet.id, `picture-x${++counter}`, spec, placementForBox(box, geometry, outer.anchorType, angle)), ...altTextIn(el) })
    } else if (el.localName === 'grpSp') {
      // Children are placed in the group's child coordinate space (chOff/chExt), mapped onto the group's box.
      const xfrm = path(el, 'grpSpPr', 'xfrm')
      const off = child(xfrm, 'off')
      const ext = child(xfrm, 'ext')
      const chOff = child(xfrm, 'chOff')
      const chExt = child(xfrm, 'chExt')
      const groupBox = boxOf(xfrm, box)
      const sx = (numAttr(ext, 'cx') ?? 1) / (numAttr(chExt, 'cx') || numAttr(ext, 'cx') || 1)
      const sy = (numAttr(ext, 'cy') ?? 1) / (numAttr(chExt, 'cy') || numAttr(ext, 'cy') || 1)
      const ox = numAttr(chOff, 'x') ?? numAttr(off, 'x') ?? 0
      const oy = numAttr(chOff, 'y') ?? numAttr(off, 'y') ?? 0
      const groupAngle = angle + (numAttr(xfrm, 'rot') ?? 0) / 60000
      for (const member of children(el)) {
        if (!['sp', 'cxnSp', 'pic', 'grpSp'].includes(member.localName)) continue
        const mx = member.localName === 'grpSp' ? path(member, 'grpSpPr', 'xfrm') : path(member, 'spPr', 'xfrm')
        const mOff = child(mx, 'off')
        const mExt = child(mx, 'ext')
        const memberBox: Box = {
          left: groupBox.left + (((numAttr(mOff, 'x') ?? 0) - ox) * sx) / EMU_PER_PX,
          top: groupBox.top + (((numAttr(mOff, 'y') ?? 0) - oy) * sy) / EMU_PER_PX,
          width: Math.max(1, ((numAttr(mExt, 'cx') ?? 0) * sx) / EMU_PER_PX),
          height: Math.max(1, ((numAttr(mExt, 'cy') ?? 0) * sy) / EMU_PER_PX),
        }
        visit(member, memberBox, groupAngle + (numAttr(mx, 'rot') ?? 0) / 60000)
      }
    }
  }

  const base: Box = { left: outer.left, top: outer.top, width: outer.width, height: outer.height }
  if (object.localName === 'grpSp') {
    ctx.report.approximated(PART, `Group "${input.name}" on ${sheet.name} was ungrouped (its shapes are kept separately)`)
    visit(object, base, 0)
  } else {
    visit(object, boxOf(child(child(object, 'spPr'), 'xfrm'), base), outer.angle)
  }
  if (approximations) ctx.report.approximated(PART, `${approximations} shape(s) on ${sheet.name} have outlines the app draws as the nearest basic shape`)
  return out
}

// ------------------------------------------------------------------ export

function solidFill(color: string, alpha = 1): string {
  return xml('a:solidFill', {}, xml('a:srgbClr', { val: hexOut(color) }, alpha < 1 ? xml('a:alpha', { val: Math.round(alpha * 100000) }) : ''))
}

function paragraphs(t: ShapeText): string {
  const rPr = (tag: string) => xml(tag, { lang: 'en-US', sz: Math.round(t.size * 100), b: t.bold ? 1 : undefined, i: t.italic ? 1 : undefined, u: t.underline ? 'sng' : undefined },
    solidFill(t.color), xml('a:latin', { typeface: t.font }), xml('a:cs', { typeface: t.font }))
  const algn = t.align === 'center' ? 'ctr' : t.align === 'right' ? 'r' : 'l'
  return t.text.split(/\r?\n/).map((line) => xml('a:p', {}, xml('a:pPr', { algn }), line ? xml('a:r', {}, rPr('a:rPr'), xmlText('a:t', line)) : '', rPr('a:endParaRPr'))).join('')
}

/** The xdr:sp / xdr:cxnSp element for a shape in a w x h px box. */
export function shapeXml(spec: ShapeSpec, shapeId: number, box: { width: number; height: number; off: { x: number; y: number } }, angle: number, drawing?: UniverDrawing): string {
  const lineKind = LINE_KINDS.has(spec.kind)
  const prst = spec.preset ?? TO_PRESET[spec.kind]
  const xfrm = xml('a:xfrm', { rot: angle ? Math.round(angle * 60000) : undefined, flipH: spec.flipH ? 1 : undefined, flipV: spec.flipV ? 1 : undefined },
    xml('a:off', { x: Math.round(box.off.x), y: Math.round(box.off.y) }),
    xml('a:ext', { cx: Math.round(box.width * EMU_PER_PX), cy: Math.round(box.height * EMU_PER_PX) }))
  const av = Object.entries(spec.adjust ?? {}).map(([name, value]) => xml('a:gd', { name, fmla: `val ${Math.round(value)}` })).join('')
  const geom = xml('a:prstGeom', { prst }, xml('a:avLst', {}, av))
  const fill = lineKind ? '' : spec.fill ? solidFill(spec.fill, 1 - (spec.fillTransparency ?? 0)) : xml('a:noFill')
  const ln = spec.line && spec.lineWidth > 0
    ? xml('a:ln', { w: Math.round(spec.lineWidth * EMU_PER_PT) }, solidFill(spec.line), xml('a:prstDash', { val: DASH_OUT[spec.dash] }),
      lineKind && spec.headEnd && spec.headEnd !== 'none' ? xml('a:headEnd', { type: spec.headEnd === 'arrow' ? 'arrow' : spec.headEnd }) : '',
      lineKind && spec.tailEnd && spec.tailEnd !== 'none' ? xml('a:tailEnd', { type: spec.tailEnd === 'arrow' ? 'arrow' : spec.tailEnd }) : '')
    : xml('a:ln', {}, xml('a:noFill'))
  const effects = spec.shadow
    ? xml('a:effectLst', {}, xml('a:outerShdw', { blurRad: 50800, dist: 38100, dir: 2700000, algn: 'tl', rotWithShape: 0 }, xml('a:prstClr', { val: 'black' }, xml('a:alpha', { val: 40000 }))))
    : ''
  const spPr = xml('xdr:spPr', {}, xfrm, geom, fill, ln, effects)
  const cNvPr = cNvPrXml(shapeId, spec.name, drawing)
  if (lineKind) {
    return xml('xdr:cxnSp', { macro: spec.macro ?? '' }, xml('xdr:nvCxnSpPr', {}, cNvPr, xml('xdr:cNvCxnSpPr')), spPr)
  }
  const t = spec.text
  const anchor = t?.vAlign === 'middle' ? 'ctr' : t?.vAlign === 'bottom' ? 'b' : 't'
  const body = t
    ? xml('xdr:txBody', {}, xml('a:bodyPr', { vertOverflow: 'clip', horzOverflow: 'clip', wrap: 'square', rtlCol: 0, anchor }), xml('a:lstStyle'), paragraphs(t))
    : ''
  return xml('xdr:sp', { macro: spec.macro ?? '', textlink: '' },
    xml('xdr:nvSpPr', {}, cNvPr, xml('xdr:cNvSpPr', { txBox: spec.kind === 'textbox' ? 1 : undefined })), spPr, body)
}

/** Range text of a linked picture as Excel's camera stores it: no sheet name when the source is the picture's own sheet. */
export function cameraRange(formula: string, ownSheet: string): string {
  const text = formula.replace(/^=/, '').trim()
  const bang = text.lastIndexOf('!')
  if (bang < 0) return text
  const sheet = text.slice(0, bang)
  return sheet === ownSheet || sheet === quoteSheetName(ownSheet) ? text.slice(bang + 1) : text
}

function unbase64(value: string): Uint8Array {
  const binary = atob(value)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

/**
 * Anchor for a `sheet-object` drawing (shape, text box, connector or linked
 * picture). Form controls return null: controls.ts writes them.
 */
export function objectAnchor(ctx: ExportContext, sheet: ExportSheet, drawing: UniverDrawing, geometry: SheetGeometry): AnchorOut | null {
  const spec = readObject((drawing.data as { object?: unknown } | undefined)?.object)
  if (!spec || spec.type === 'control') return null
  const angle = ((drawing.transform?.angle ?? 0) % 360 + 360) % 360
  const base = placementForExport(drawing, geometry)
  // Excel anchors a shape turned by 45-135 or 225-315 degrees by its turned bounds (width and height swapped around the centre).
  const swapped = (angle >= 45 && angle < 135) || (angle >= 225 && angle < 315)
  let placement = base
  if (swapped) {
    const cx = base.left + base.width / 2
    const cy = base.top + base.height / 2
    const turned = { left: cx - base.height / 2, top: cy - base.width / 2, width: base.height, height: base.width }
    const p = placementForBox(turned, geometry, base.anchorType, 0)
    placement = { ...base, from: p.from, to: p.to }
  }
  const offX = (base.left - ROW_HEADER_PX) * EMU_PER_PX
  const offY = (base.top - COLUMN_HEADER_PX) * EMU_PER_PX
  if (spec.type === 'shape') {
    return {
      placement,
      build: async (_drawingPath, shapeId) => shapeXml(spec, shapeId, { width: base.width, height: base.height, off: { x: offX, y: offY } }, angle, drawing),
    }
  }
  // Linked picture: a picture with the camera extension; the stored image is a placeholder.
  // Excel needs a non-zero spid to keep the link (checked in Excel 16); no legacy VML shape is needed.
  if (angle) ctx.report.approximated(PART, `Linked picture "${spec.name}" was exported without its rotation`)
  return {
    placement,
    build: async (drawingPath, shapeId) => {
      const mediaPath = ctx.pkg.freePath((n) => `xl/media/image${n}.png`)
      ctx.pkg.setBytes(mediaPath, unbase64(PLACEHOLDER_PNG))
      await ctx.pkg.addDefault('png', 'image/png')
      const rid = await ctx.pkg.addRel(drawingPath, REL.image, mediaPath)
      const camera = xml('a:extLst', {}, xml('a:ext', { uri: CAMERA_URI }, xml('a14:cameraTool', { 'xmlns:a14': NS_A14, cellRange: cameraRange(spec.formula, sheet.name), spid: `_x0000_s${shapeId}` })))
      return xml('xdr:pic', {},
        xml('xdr:nvPicPr', {}, cNvPrXml(shapeId, spec.name, drawing), xml('xdr:cNvPicPr', {}, xml('a:picLocks', { noChangeAspect: 1, noChangeArrowheads: 1 }), camera)),
        xml('xdr:blipFill', {}, xml('a:blip', { 'r:embed': rid }), xml('a:srcRect'), xml('a:stretch', {}, xml('a:fillRect'))),
        xml('xdr:spPr', { bwMode: 'auto' },
          xml('a:xfrm', {}, xml('a:off', { x: Math.round(offX), y: Math.round(offY) }), xml('a:ext', { cx: Math.round(base.width * EMU_PER_PX), cy: Math.round(base.height * EMU_PER_PX) })),
          xml('a:prstGeom', { prst: 'rect' }, xml('a:avLst')), xml('a:noFill'),
          spec.border ? xml('a:ln', { w: 9525 }, solidFill(spec.border)) : xml('a:ln', {}, xml('a:noFill'))))
    },
  }
}

export type { Marker }
