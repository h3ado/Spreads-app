/**
 * Floating objects: shapes and text boxes, form controls and linked pictures.
 *
 * Each object is a Univer floating-DOM drawing (drawingType 8) whose
 * `componentKey` is OBJECT_COMPONENT_KEY and whose `data` is `{ object:
 * ObjectSpec }`, exactly as charts store `{ spec }`. The drawing's own
 * `transform` (pixels, headers included) is the object's box and its
 * `transform.angle` is its rotation (Univer turns the box and its selection
 * outline), and `anchorType` is Excel's "move and size with cells" ('1'), "move but don't
 * size" ('0') or "don't move or size" ('2'). Everything here is plain JSON and
 * pure: no Univer, no DOM.
 */

export const OBJECT_COMPONENT_KEY = 'sheet-object'

// ------------------------------------------------------------------ shapes

export const SHAPE_KINDS = [
  'rect', 'roundRect', 'ellipse', 'triangle', 'rightArrow', 'line', 'arrow', 'elbow', 'callout', 'star5', 'textbox',
] as const
export type ShapeKind = (typeof SHAPE_KINDS)[number]

export const SHAPE_LABELS: Record<ShapeKind, string> = {
  rect: 'Rectangle',
  roundRect: 'Rounded Rectangle',
  ellipse: 'Oval',
  triangle: 'Triangle',
  rightArrow: 'Right Arrow',
  line: 'Line',
  arrow: 'Arrow',
  elbow: 'Elbow Connector',
  callout: 'Callout',
  star5: 'Star',
  textbox: 'Text Box',
}

/** Kinds drawn as an open path from one corner of the box to the other (no fill, no text). */
export const LINE_KINDS: ReadonlySet<ShapeKind> = new Set(['line', 'arrow', 'elbow'])

export type Dash = 'solid' | 'dash' | 'dot' | 'dashDot' | 'longDash'
export type ArrowHead = 'none' | 'triangle' | 'arrow' | 'oval'
export type HAlign = 'left' | 'center' | 'right'
export type VAlign = 'top' | 'middle' | 'bottom'

export interface ShapeText {
  text: string
  font: string
  /** Points. */
  size: number
  color: string
  bold: boolean
  italic: boolean
  underline: boolean
  align: HAlign
  vAlign: VAlign
}

export interface ShapeSpec {
  type: 'shape'
  kind: ShapeKind
  name: string
  /** CSS colour, or null for no fill. */
  fill: string | null
  /** 0 opaque .. 1 clear. */
  fillTransparency?: number
  /** CSS colour, or null for no outline. */
  line: string | null
  /** Points. */
  lineWidth: number
  dash: Dash
  headEnd?: ArrowHead
  tailEnd?: ArrowHead
  shadow: boolean
  flipH: boolean
  flipV: boolean
  text: ShapeText | null
  /** Excel preset name kept from an imported file when it has no kind here (drawn as `kind`). */
  preset?: string
  /** Preset adjustments kept from an imported file (`adj`, `adj1`…), Excel's 1/100000 units. */
  adjust?: Record<string, number>
  /** Excel macro name assigned to the shape (kept, not run). */
  macro?: string
}

// ------------------------------------------------------------------ form controls

export const CONTROL_KINDS = ['button', 'checkbox', 'dropdown', 'listbox', 'scrollbar', 'spinner', 'option', 'groupbox', 'label'] as const
export type ControlKind = (typeof CONTROL_KINDS)[number]

export const CONTROL_LABELS: Record<ControlKind, string> = {
  button: 'Button',
  checkbox: 'Check Box',
  dropdown: 'Combo Box',
  listbox: 'List Box',
  scrollbar: 'Scroll Bar',
  spinner: 'Spin Button',
  option: 'Option Button',
  groupbox: 'Group Box',
  label: 'Label',
}

export interface ControlSpec {
  type: 'control'
  kind: ControlKind
  name: string
  /** Caption of buttons, check boxes, option buttons, group boxes and labels. */
  label: string
  /** Cell the control writes to and follows, as Excel writes it: `$D$2` or `Sheet2!$D$2`. */
  linkedCell?: string
  /** Items of a combo or list box: a range such as `$A$1:$A$5`. */
  inputRange?: string
  /** Check box state when no cell is linked: 'checked' | 'unchecked' | 'mixed'. */
  checked?: 'checked' | 'unchecked' | 'mixed'
  /** Current value (scroll bar, spin button) or 1-based selection (combo/list box) when no cell is linked. */
  value?: number
  min?: number
  max?: number
  step?: number
  page?: number
  /** Scroll bar orientation; null/undefined picks from the box's shape. */
  horizontal?: boolean
  /** Combo box: number of lines in the open list. */
  dropLines?: number
  /** Button: name of the app action (or later a script) to run. */
  macro?: string
  /** Shaded (3-D) look. Excel's default is flat for new controls. */
  threeD?: boolean
}

// ------------------------------------------------------------------ linked pictures

export interface PictureSpec {
  type: 'picture'
  name: string
  /** Source range formula, as Excel stores it: `=Sheet1!$A$1:$C$5`. */
  formula: string
  /** Show the source sheet's gridlines in the picture. */
  gridlines?: boolean
  /** Outline drawn around the picture. */
  border?: string | null
}

export type ObjectSpec = ShapeSpec | ControlSpec | PictureSpec

// ------------------------------------------------------------------ defaults

export const DEFAULT_FILL = '#4472c4'
export const DEFAULT_LINE = '#2f528f'

export function defaultText(kind: ShapeKind): ShapeText {
  const box = kind === 'textbox'
  return { text: '', font: 'Calibri', size: 11, color: box ? '#000000' : '#ffffff', bold: false, italic: false, underline: false, align: box ? 'left' : 'center', vAlign: box ? 'top' : 'middle' }
}

export function createShape(kind: ShapeKind, name: string): ShapeSpec {
  const line = LINE_KINDS.has(kind)
  if (kind === 'textbox') {
    return { type: 'shape', kind, name, fill: '#ffffff', line: '#000000', lineWidth: 0.75, dash: 'solid', shadow: false, flipH: false, flipV: false, text: defaultText(kind) }
  }
  return {
    type: 'shape', kind, name,
    fill: line ? null : DEFAULT_FILL,
    line: line ? '#4472c4' : DEFAULT_LINE,
    lineWidth: line ? 1.5 : 1,
    dash: 'solid',
    headEnd: line ? 'none' : undefined,
    tailEnd: line ? (kind === 'line' ? 'none' : 'triangle') : undefined,
    shadow: false,
    flipH: false,
    flipV: false,
    text: line ? null : defaultText(kind),
  }
}

export function createControl(kind: ControlKind, name: string): ControlSpec {
  const base: ControlSpec = { type: 'control', kind, name, label: name }
  switch (kind) {
    case 'checkbox': return { ...base, checked: 'unchecked' }
    case 'option': return { ...base, checked: 'unchecked' }
    case 'dropdown': return { ...base, label: '', value: 0, dropLines: 8 }
    case 'listbox': return { ...base, label: '', value: 0 }
    case 'scrollbar': return { ...base, label: '', value: 0, min: 0, max: 100, step: 1, page: 10 }
    case 'spinner': return { ...base, label: '', value: 0, min: 0, max: 100, step: 1 }
    default: return base
  }
}

export function createPicture(formula: string, name: string): PictureSpec {
  return { type: 'picture', name, formula: formula.startsWith('=') ? formula : `=${formula}`, gridlines: false, border: null }
}

/** Default box of a new object, in pixels. */
export function defaultSize(spec: ObjectSpec): { width: number; height: number } {
  if (spec.type === 'control') {
    switch (spec.kind) {
      case 'checkbox': case 'option': return { width: 110, height: 22 }
      case 'dropdown': return { width: 130, height: 22 }
      case 'listbox': return { width: 120, height: 90 }
      case 'scrollbar': return { width: 160, height: 18 }
      case 'spinner': return { width: 22, height: 40 }
      case 'groupbox': return { width: 180, height: 110 }
      case 'button': return { width: 100, height: 32 }
      default: return { width: 100, height: 22 }
    }
  }
  if (spec.type === 'picture') return { width: 240, height: 120 }
  if (LINE_KINDS.has(spec.kind)) return { width: 150, height: 60 }
  if (spec.kind === 'textbox') return { width: 180, height: 60 }
  return { width: 150, height: 100 }
}

// ------------------------------------------------------------------ reading stored data

const COLOR = /^(#[0-9a-f]{3,8}|rgba?\([^)]*\)|[a-z]+)$/i
const str = (value: unknown, fallback: string): string => (typeof value === 'string' ? value : fallback)
const num = (value: unknown, fallback: number): number => (typeof value === 'number' && Number.isFinite(value) ? value : fallback)
const color = (value: unknown, fallback: string | null): string | null => (value === null ? null : typeof value === 'string' && COLOR.test(value) ? value : fallback)
const oneOf = <T extends string>(value: unknown, list: readonly T[], fallback: T): T => (list.includes(value as T) ? (value as T) : fallback)

function readText(raw: unknown, kind: ShapeKind): ShapeText | null {
  if (!raw || typeof raw !== 'object') return null
  const t = raw as Record<string, unknown>
  const d = defaultText(kind)
  return {
    text: str(t.text, ''),
    font: str(t.font, d.font),
    size: Math.max(1, Math.min(409, num(t.size, d.size))),
    color: color(t.color, d.color) ?? d.color,
    bold: t.bold === true,
    italic: t.italic === true,
    underline: t.underline === true,
    align: oneOf(t.align, ['left', 'center', 'right'] as const, d.align),
    vAlign: oneOf(t.vAlign, ['top', 'middle', 'bottom'] as const, d.vAlign),
  }
}

/** Validates an object read from a drawing (files can be hand-edited); null when it is not one. */
export function readObject(raw: unknown): ObjectSpec | null {
  if (!raw || typeof raw !== 'object') return null
  const o = raw as Record<string, unknown>
  if (o.type === 'shape') {
    const kind = oneOf(o.kind, SHAPE_KINDS, 'rect')
    const d = createShape(kind, '')
    const shape: ShapeSpec = {
      type: 'shape', kind,
      name: str(o.name, SHAPE_LABELS[kind]),
      fill: color(o.fill, d.fill),
      line: color(o.line, d.line),
      lineWidth: Math.max(0, Math.min(100, num(o.lineWidth, d.lineWidth))),
      dash: oneOf(o.dash, ['solid', 'dash', 'dot', 'dashDot', 'longDash'] as const, 'solid'),
      shadow: o.shadow === true,
      flipH: o.flipH === true,
      flipV: o.flipV === true,
      text: LINE_KINDS.has(kind) ? null : readText(o.text, kind),
    }
    if (typeof o.fillTransparency === 'number') shape.fillTransparency = Math.max(0, Math.min(1, o.fillTransparency))
    if (LINE_KINDS.has(kind) || o.headEnd || o.tailEnd) {
      shape.headEnd = oneOf(o.headEnd, ['none', 'triangle', 'arrow', 'oval'] as const, 'none')
      shape.tailEnd = oneOf(o.tailEnd, ['none', 'triangle', 'arrow', 'oval'] as const, 'none')
    }
    if (typeof o.preset === 'string') shape.preset = o.preset
    if (o.adjust && typeof o.adjust === 'object') shape.adjust = Object.fromEntries(Object.entries(o.adjust as Record<string, unknown>).filter(([, v]) => typeof v === 'number')) as Record<string, number>
    if (typeof o.macro === 'string' && o.macro) shape.macro = o.macro
    return shape
  }
  if (o.type === 'control') {
    const kind = oneOf(o.kind, CONTROL_KINDS, 'button')
    const control: ControlSpec = { ...createControl(kind, ''), name: str(o.name, CONTROL_LABELS[kind]), label: str(o.label, '') }
    for (const key of ['linkedCell', 'inputRange', 'macro'] as const) if (typeof o[key] === 'string' && o[key]) control[key] = o[key] as string
    for (const key of ['value', 'min', 'max', 'step', 'page', 'dropLines'] as const) if (typeof o[key] === 'number' && Number.isFinite(o[key])) control[key] = o[key] as number
    if (o.checked === 'checked' || o.checked === 'unchecked' || o.checked === 'mixed') control.checked = o.checked
    if (typeof o.horizontal === 'boolean') control.horizontal = o.horizontal
    if (o.threeD === true) control.threeD = true
    return control
  }
  if (o.type === 'picture') {
    const formula = str(o.formula, '')
    if (!formula) return null
    return { type: 'picture', name: str(o.name, 'Picture'), formula: formula.startsWith('=') ? formula : `=${formula}`, gridlines: o.gridlines === true, border: color(o.border, null) }
  }
  return null
}

// ------------------------------------------------------------------ control values

/** Keeps a scroll bar or spin button value inside [min, max] on its step grid, as Excel does. */
export function clampValue(control: Pick<ControlSpec, 'min' | 'max'>, value: number): number {
  const min = Math.min(control.min ?? 0, control.max ?? 100)
  const max = Math.max(control.min ?? 0, control.max ?? 100)
  return Math.max(min, Math.min(max, Math.round(value)))
}

/** The number a linked cell's content means to a control (Excel reads TRUE as 1, text numbers as numbers). */
export function cellNumber(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  if (typeof value === 'boolean') return value ? 1 : 0
  if (typeof value === 'string' && value.trim() !== '' && Number.isFinite(Number(value))) return Number(value)
  return null
}

/** Check box state for a linked cell's value: TRUE checked, FALSE unchecked, #N/A mixed, anything else unchecked. */
export function checkboxState(value: unknown): 'checked' | 'unchecked' | 'mixed' {
  if (value === true || value === 1 || value === 'TRUE') return 'checked'
  if (value === '#N/A') return 'mixed'
  return 'unchecked'
}

/** Next name for a new object of a kind, Excel style ("Rectangle 3", "Check Box 2"). */
export function nextName(base: string, taken: Iterable<string>): string {
  const used = new Set(taken)
  let n = 1
  while (used.has(`${base} ${n}`)) n++
  return `${base} ${n}`
}
