/**
 * The glue between floating objects (shapes, form controls, linked pictures)
 * and the spreadsheet engine, built the way charts are (src/charts/controller.ts):
 * an object is a Univer floating-DOM drawing whose `data` holds `{ object }`,
 * so it is saved in the workbook snapshot, every change is one drawing
 * command (undo/redo, unsaved-changes flag) and Univer moves, resizes and
 * anchors it to cells. This class adds the rest: inserting by click-drag,
 * formatting, z-order, copy/paste, two-way binding of controls to cells
 * (cell writes are ordinary undoable cell commands), and live linked pictures.
 */
import type { FUniver, ICommandInfo, IDisposable, Univer, Workbook } from '@univerjs/presets'
import { ArrangeTypeEnum, CommandType, ICommandService, IUniverInstanceService } from '@univerjs/presets'
import type { ISheetFloatDom } from '@univerjs/preset-sheets-drawing'
import {
  IDrawingManagerService, InsertSheetDrawingCommand, ISheetDrawingService, RemoveSheetDrawingCommand, SetDrawingArrangeCommand,
  SetSheetDrawingCommand,
} from '@univerjs/preset-sheets-drawing'
import { columnName } from '../io/a1'
import { cellOfValue, quoteSheetName } from '../whatif/refs'
import { optionGroups, type Placed } from './groups'
import {
  clampValue, CONTROL_LABELS, type ControlKind, type ControlSpec, createControl, createPicture, createShape, defaultSize, nextName, OBJECT_COMPONENT_KEY,
  LINE_KINDS, type ObjectSpec, type PictureSpec, readObject, SHAPE_LABELS, type ShapeKind,
} from './model'
import { controlState, pictureLayout, placedObjects, resolveRef } from './state'
import type { ControlState } from './svg'

export const PANEL_COMPONENT_KEY = 'sheet-object-panel'
const PANEL_SIDEBAR_ID = 'sheet-object-panel'
const DRAWING_TYPE_DOM = 8
const DRAWING_TYPE_IMAGE = 0

export interface ObjectRef {
  id: string
  unitId: string
  sheetId: string
  spec: ObjectSpec
}

export interface Box { left: number; top: number; width: number; height: number }
export type AnchorType = '0' | '1' | '2'
export type Arrange = 'forward' | 'backward' | 'front' | 'back'

interface Marker { column: number; columnOffset: number; row: number; rowOffset: number }

function newId(): string {
  return `obj-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
}

const isObjectDrawing = (drawing: unknown): drawing is ISheetFloatDom => !!drawing && (drawing as ISheetFloatDom).componentKey === OBJECT_COMPONENT_KEY

const payload = (spec: ObjectSpec): ISheetFloatDom['data'] => ({ object: spec }) as unknown as ISheetFloatDom['data']

/** An app action a button can run: the macro name is the key. */
export type ButtonAction = (context: { objectId: string; unitId: string; sheetId: string }) => void

interface Clip { unitId: string; sheetId: string; items: Array<{ spec: ObjectSpec; box: Box; anchorType: AnchorType; angle: number }> }

export class ObjectsController {
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly instances: IUniverInstanceService
  private readonly drawingService: ISheetDrawingService
  private readonly drawingManager: IDrawingManagerService
  private readonly index = new Map<string, ObjectRef[]>()
  private readonly listeners = new Set<() => void>()
  private readonly actions = new Map<string, ButtonAction>()
  private version = 0
  private frame = 0
  private selectedId: string | null = null
  private panel: IDisposable | null = null
  private panelOpen = false
  private clip: Clip | null = null
  private editingId: string | null = null
  private inserting: { overlay: HTMLDivElement; done: () => void } | null = null
  /** Last button run, for tests and the console. */
  lastAction: { name: string; objectId: string; ran: boolean } | null = null

  constructor(private readonly univer: Univer, readonly api: FUniver) {
    const injector = univer.__getInjector()
    this.commands = injector.get(ICommandService)
    this.instances = injector.get(IUniverInstanceService)
    this.drawingService = injector.get(ISheetDrawingService)
    this.drawingManager = injector.get(IDrawingManagerService)
    this.disposables.push(
      api.addEvent(api.Event.CommandExecuted, (command) => this.onCommand(command as ICommandInfo)),
      api.addEvent(api.Event.WorkbookDisposed, ({ unitId }) => this.dropWorkbook(unitId)),
      api.addEvent(api.Event.ActiveSheetChanged, () => this.bump()),
    )
    const focus = this.drawingManager.focus$.subscribe((focused) => {
      const ref = focused.length === 1 ? this.find(focused[0].drawingId) : null
      this.setSelected(ref ? ref.id : null)
    })
    this.disposables.push({ dispose: () => focus.unsubscribe() })
    window.addEventListener('keydown', this.onKeyDown, true)
    document.addEventListener('copy', this.onForeignCopy, true)
    this.disposables.push({
      dispose: () => {
        window.removeEventListener('keydown', this.onKeyDown, true)
        document.removeEventListener('copy', this.onForeignCopy, true)
      },
    })
    // Built-in actions a button can run by name, next to whatever the app registers.
    this.registerAction('Recalculate', () => void this.commands.executeCommand('sheet.command.set-formula-calculation-start', { forceCalculation: true }))
  }

  dispose(): void {
    this.cancelInsert()
    this.closePanel()
    this.cancelFrame()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.index.clear()
    this.listeners.clear()
  }

  // ------------------------------------------------------------------ change notification

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  /** Frames redraw on the next animation frame; many cell edits in one tick cost one redraw. */
  bump(): void {
    if (this.frame) return
    // Next animation frame, or a short timer when the page is in the background (no frames there).
    let timer: ReturnType<typeof setTimeout> | null = null
    let raf = 0
    const run = () => {
      if (!this.frame) return
      this.frame = 0
      if (timer) clearTimeout(timer)
      if (raf) cancelAnimationFrame(raf)
      this.version++
      this.listeners.forEach((listener) => listener())
    }
    this.frame = 1
    if (typeof requestAnimationFrame === 'function') raf = requestAnimationFrame(run)
    timer = setTimeout(run, 50)
    this.cancelFrame = () => {
      this.frame = 0
      if (timer) clearTimeout(timer)
      if (raf) cancelAnimationFrame(raf)
    }
  }

  private cancelFrame: () => void = () => {}

  private onCommand(command: ICommandInfo): void {
    // Going to a cell lets go of the object, or Delete would remove it rather than the cell's contents.
    if (command.id === 'sheet.operation.set-selections' && this.selectedId) this.deselect()
    if (command.type !== CommandType.MUTATION) return
    const unitId = (command.params as { unitId?: string } | undefined)?.unitId
    if (command.id === 'sheet.mutation.set-drawing-apply' || command.id.includes('drawing')) {
      if (unitId) this.index.delete(unitId)
      if (this.selectedId && !this.find(this.selectedId)) this.setSelected(null)
      this.bump()
      return
    }
    // Controls follow their linked cells and pictures their source ranges: any change to cells, styles,
    // sizes or sheets may matter. Redraws are batched per frame and cheap when nothing changed.
    if (command.id.startsWith('sheet.mutation.') && unitId && this.objects(unitId).some((o) => o.spec.type !== 'shape')) this.bump()
  }

  private dropWorkbook(unitId: string): void {
    this.index.delete(unitId)
    if (this.clip?.unitId === unitId) this.clip = null
    this.selectedId = null
    this.closePanel()
    this.bump()
  }

  // ------------------------------------------------------------------ lookups

  private workbook(unitId?: string): Workbook | null {
    const fWorkbook = unitId ? this.api.getWorkbook(unitId) : this.api.getActiveWorkbook()
    return fWorkbook ? fWorkbook.getWorkbook() : null
  }

  /** Every object in a workbook, all sheets. */
  objects(unitId?: string): ObjectRef[] {
    const id = unitId ?? this.workbook()?.getUnitId()
    if (!id) return []
    const cached = this.index.get(id)
    if (cached) return cached
    const refs: ObjectRef[] = []
    for (const sheet of this.workbook(id)?.getSheets() ?? []) {
      const sheetId = sheet.getSheetId()
      for (const drawing of Object.values(this.drawingService.getDrawingData(id, sheetId) ?? {})) {
        if (!isObjectDrawing(drawing)) continue
        const spec = readObject((drawing.data as { object?: unknown } | undefined)?.object)
        if (spec) refs.push({ id: drawing.drawingId, unitId: id, sheetId, spec })
      }
    }
    this.index.set(id, refs)
    return refs
  }

  find(id: string | null | undefined, unitId?: string): ObjectRef | null {
    if (!id) return null
    return this.objects(unitId).find((o) => o.id === id) ?? null
  }

  drawing(ref: Pick<ObjectRef, 'unitId' | 'sheetId' | 'id'>): ISheetFloatDom | null {
    const drawing = this.drawingService.getDrawingByParam({ unitId: ref.unitId, subUnitId: ref.sheetId, drawingId: ref.id })
    return isObjectDrawing(drawing) ? drawing : null
  }

  box(id: string): Box | null {
    const ref = this.find(id)
    const t = ref && this.drawing(ref)?.transform
    return t ? { left: t.left ?? 0, top: t.top ?? 0, width: t.width ?? 0, height: t.height ?? 0 } : null
  }

  anchorType(id: string): AnchorType {
    const ref = this.find(id)
    const type = ref && (this.drawing(ref) as { anchorType?: AnchorType } | null)?.anchorType
    return type === '0' || type === '2' ? type : '1'
  }

  /** The sheet's objects with boxes, bottom first. */
  placed(unitId: string, sheetId: string): Placed[] {
    const data = this.drawingService.getDrawingData(unitId, sheetId) ?? {}
    const order = this.drawingManager.getDrawingOrder(unitId, sheetId) ?? []
    return placedObjects(data as Record<string, unknown>, order)
  }

  // ------------------------------------------------------------------ geometry

  /** Cell marker at a sheet pixel position (headers included, as `transform`). */
  private markerAt(unitId: string, sheetId: string, x: number, y: number): Marker {
    const fSheet = this.api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)
    const skeleton = fSheet?.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null | undefined
    const worksheet = fSheet?.getSheet()
    const headerX = skeleton?.rowHeaderWidth ?? 46
    const headerY = skeleton?.columnHeaderHeight ?? 20
    const width = (c: number) => skeleton?.columnWidthAccumulation ? skeleton.columnWidthAccumulation[c] - (c ? skeleton.columnWidthAccumulation[c - 1] : 0) : worksheet?.getColumnWidth(c) ?? 88
    const height = (r: number) => skeleton?.rowHeightAccumulation ? skeleton.rowHeightAccumulation[r] - (r ? skeleton.rowHeightAccumulation[r - 1] : 0) : worksheet?.getRowHeight(r) ?? 24
    const columns = worksheet?.getColumnCount() ?? 26
    const rows = worksheet?.getRowCount() ?? 1000
    let gx = Math.max(0, x - headerX)
    let column = 0
    while (column < columns - 1 && gx >= width(column)) gx -= width(column++)
    let gy = Math.max(0, y - headerY)
    let row = 0
    while (row < rows - 1 && gy >= height(row)) gy -= height(row++)
    return { column, columnOffset: gx, row, rowOffset: gy }
  }

  private position(unitId: string, sheetId: string, box: Box) {
    return {
      transform: { left: box.left, top: box.top, width: box.width, height: box.height, angle: 0, flipX: false, flipY: false },
      sheetTransform: { from: this.markerAt(unitId, sheetId, box.left, box.top), to: this.markerAt(unitId, sheetId, box.left + box.width, box.top + box.height) },
      axisAlignSheetTransform: { from: this.markerAt(unitId, sheetId, box.left, box.top), to: this.markerAt(unitId, sheetId, box.left + box.width, box.top + box.height) },
    }
  }

  /** Where a new object goes when it is not drawn: next to the active cell, staggered off existing objects. */
  private defaultBox(spec: ObjectSpec): Box {
    const fSheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const range = this.api.getActiveWorkbook()?.getActiveRange()?.getRange()
    const skeleton = fSheet?.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null | undefined
    let left = 120
    let top = 60
    if (skeleton?.columnWidthAccumulation && range) {
      const c = Math.min(range.endColumn + 1, skeleton.columnWidthAccumulation.length - 1)
      left = skeleton.rowHeaderWidth + (c > 0 ? skeleton.columnWidthAccumulation[c - 1] : 0) + 8
      top = skeleton.columnHeaderHeight + (range.startRow > 0 ? skeleton.rowHeightAccumulation[range.startRow - 1] : 0) + 4
    }
    const unitId = this.workbook()?.getUnitId()
    const sheetId = fSheet?.getSheetId()
    const taken = unitId && sheetId ? this.placed(unitId, sheetId).map((p) => p.box) : []
    while (taken.some((b) => Math.abs(b.left - left) < 4 && Math.abs(b.top - top) < 4)) {
      left += 20
      top += 20
    }
    return { left, top, ...defaultSize(spec) }
  }

  // ------------------------------------------------------------------ inserting

  private names(unitId: string): string[] {
    return this.objects(unitId).map((o) => o.spec.name)
  }

  /** Inserts an object (one undo step). Without a box it goes next to the selection. */
  insert(spec: ObjectSpec, box?: Box, options: { sheetId?: string; anchorType?: AnchorType; select?: boolean; id?: string; angle?: number } = {}): string | null {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return null
    const unitId = fWorkbook.getId()
    const sheetId = options.sheetId ?? fWorkbook.getActiveSheet().getSheetId()
    const id = options.id ?? newId()
    const place = box ?? this.defaultBox(spec)
    const rounded = { left: Math.round(place.left), top: Math.round(place.top), width: Math.max(2, Math.round(place.width)), height: Math.max(2, Math.round(place.height)) }
    const position = this.position(unitId, sheetId, rounded)
    position.transform.angle = options.angle ?? 0
    const drawing = {
      unitId,
      subUnitId: sheetId,
      drawingId: id,
      drawingType: DRAWING_TYPE_DOM,
      componentKey: OBJECT_COMPONENT_KEY,
      ...position,
      // Excel's defaults: shapes and pictures move and size with cells, controls move but don't size.
      anchorType: options.anchorType ?? (spec.type === 'control' ? '0' : '1'),
      data: payload(spec),
      allowTransform: true,
    }
    const ok = this.commands.syncExecuteCommand(InsertSheetDrawingCommand.id, { unitId, drawings: [drawing] })
    if (!ok) return null
    this.index.delete(unitId)
    if (options.select !== false) this.select(id)
    return id
  }

  /** Where a new object of this kind would go (beside the selection, clear of the objects already there). */
  placeFor(spec: ObjectSpec): Box {
    return this.defaultBox(spec)
  }

  /**
   * A static picture (Insert › Screenshot), as Univer's own image drawing: placed beside the
   * selection like a new object, moving and sizing with the cells. One undo step.
   */
  insertImage(source: string, size: { width: number; height: number }, title: string): string | null {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook || !/^data:image\/(png|jpeg);base64,/.test(source)) return null
    const unitId = fWorkbook.getId()
    const sheetId = fWorkbook.getActiveSheet().getSheetId()
    const at = this.defaultBox(createPicture('', title))
    const box = { left: Math.round(at.left), top: Math.round(at.top), width: Math.max(8, Math.round(size.width)), height: Math.max(8, Math.round(size.height)) }
    const id = newId()
    const drawing = { unitId, subUnitId: sheetId, drawingId: id, drawingType: DRAWING_TYPE_IMAGE, imageSourceType: 'BASE64', source, title, description: '', ...this.position(unitId, sheetId, box), anchorType: '1' }
    return this.commands.syncExecuteCommand(InsertSheetDrawingCommand.id, { unitId, drawings: [drawing] }) ? id : null
  }

  insertShape(kind: ShapeKind, box?: Box): string | null {
    const unitId = this.workbook()?.getUnitId()
    if (!unitId) return null
    const base = kind === 'textbox' ? 'TextBox' : SHAPE_LABELS[kind]
    return this.insert(createShape(kind, nextName(base, this.names(unitId))), box)
  }

  insertControl(kind: ControlKind, box?: Box): string | null {
    const unitId = this.workbook()?.getUnitId()
    if (!unitId) return null
    const spec = createControl(kind, nextName(CONTROL_LABELS[kind], this.names(unitId)))
    const id = this.insert(spec, box)
    if (id) this.openPanel(id)
    return id
  }

  /** A linked picture of `formula`, or of the selection when none is given. */
  insertLinkedPicture(formula?: string, box?: Box | { left: number; top: number }): string | null {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return null
    let source = formula
    if (!source) {
      const range = fWorkbook.getActiveRange()?.getRange()
      if (!range) return null
      source = `=${quoteSheetName(fWorkbook.getActiveSheet().getSheetName())}!${absolute(range)}`
    }
    const spec = createPicture(source, nextName('Picture', this.names(fWorkbook.getId())))
    if (box && 'width' in box) return this.insert(spec, box)
    // The size of the source range, as Excel's camera does.
    const layout = this.pictureLayout(fWorkbook.getId(), fWorkbook.getActiveSheet().getSheetId(), spec)
    const size = layout ? { width: layout.width / 0.75, height: layout.height / 0.75 } : defaultSize(spec)
    const at = box ?? this.defaultBox(spec)
    return this.insert(spec, { left: at.left, top: at.top, width: Math.max(20, size.width), height: Math.max(12, size.height) })
  }

  /**
   * Click-drag insertion, as in Excel: after picking a shape the next press on
   * the grid starts drawing it; a click without dragging inserts the default
   * size. Shift keeps lines straight and shapes square. Escape cancels.
   */
  beginInsert(make: () => ObjectSpec | null, onInserted?: (id: string) => void): void {
    this.cancelInsert()
    const fWorkbook = this.api.getActiveWorkbook()
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    if (!fWorkbook || !canvas) return
    const rect = canvas.getBoundingClientRect()
    const overlay = document.createElement('div')
    overlay.className = 'so-insert-overlay'
    Object.assign(overlay.style, { position: 'fixed', left: `${rect.left}px`, top: `${rect.top}px`, width: `${rect.width}px`, height: `${rect.height}px`, cursor: 'crosshair', zIndex: '50' })
    const preview = document.createElement('div')
    Object.assign(preview.style, { position: 'absolute', border: '1px dashed #217346', background: 'rgba(33,115,70,0.08)', display: 'none', pointerEvents: 'none' })
    overlay.appendChild(preview)
    let start: { x: number; y: number } | null = null
    const local = (event: PointerEvent) => ({ x: event.clientX - rect.left, y: event.clientY - rect.top })
    const bounds = (a: { x: number; y: number }, b: { x: number; y: number }, square: boolean) => {
      let w = b.x - a.x
      let h = b.y - a.y
      if (square) {
        const s = Math.max(Math.abs(w), Math.abs(h))
        w = Math.sign(w || 1) * s
        h = Math.sign(h || 1) * s
      }
      return { x: Math.min(a.x, a.x + w), y: Math.min(a.y, a.y + h), w: Math.abs(w), h: Math.abs(h), flipH: w < 0, flipV: h < 0 }
    }
    overlay.addEventListener('pointerdown', (event) => {
      event.preventDefault()
      event.stopPropagation()
      start = local(event)
      overlay.setPointerCapture(event.pointerId)
    })
    overlay.addEventListener('pointermove', (event) => {
      if (!start) return
      const b = bounds(start, local(event), event.shiftKey)
      Object.assign(preview.style, { display: 'block', left: `${b.x}px`, top: `${b.y}px`, width: `${b.w}px`, height: `${b.h}px` })
    })
    overlay.addEventListener('pointerup', (event) => {
      if (!start) return
      const end = local(event)
      const b = bounds(start, end, event.shiftKey)
      const spec = make()
      this.cancelInsert()
      if (!spec) return
      const topLeft = this.clientToSheet(rect.left + b.x, rect.top + b.y)
      const zoom = this.api.getActiveWorkbook()?.getActiveSheet()?.getZoom() || 1
      let box: Box
      if (b.w < 4 && b.h < 4) {
        box = { left: topLeft.x, top: topLeft.y, ...defaultSize(spec) }
      } else {
        box = { left: topLeft.x, top: topLeft.y, width: Math.max(4, b.w / zoom), height: Math.max(2, b.h / zoom) }
        // Lines are drawn corner to corner; dragging up or left flips them, as in Excel.
        if (spec.type === 'shape' && LINE_KINDS.has(spec.kind)) {
          spec.flipH = b.flipH
          spec.flipV = b.flipV
        }
      }
      const id = this.insert(spec, box)
      if (id) onInserted?.(id)
    })
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') this.cancelInsert()
    }
    window.addEventListener('keydown', onKey, true)
    document.body.appendChild(overlay)
    this.inserting = {
      overlay,
      done: () => {
        window.removeEventListener('keydown', onKey, true)
        overlay.remove()
      },
    }
  }

  /** Picks a shape for click-drag insertion (Insert > Shapes). */
  beginInsertShape(kind: ShapeKind): void {
    this.beginInsert(() => {
      const unitId = this.workbook()?.getUnitId()
      return unitId ? createShape(kind, nextName(kind === 'textbox' ? 'TextBox' : SHAPE_LABELS[kind], this.names(unitId))) : null
    }, (id) => {
      if (kind === 'textbox') this.editText(id)
    })
  }

  /** Picks a form control for click-drag insertion (Developer > Insert). */
  beginInsertControl(kind: ControlKind): void {
    this.beginInsert(() => {
      const unitId = this.workbook()?.getUnitId()
      return unitId ? createControl(kind, nextName(CONTROL_LABELS[kind], this.names(unitId))) : null
    }, (id) => this.openPanel(id))
  }

  cancelInsert(): void {
    this.inserting?.done()
    this.inserting = null
  }

  isInserting = (): boolean => this.inserting !== null

  /** Client (screen) coordinates to sheet pixels with headers, as `transform` uses (no frozen panes). */
  clientToSheet(clientX: number, clientY: number): { x: number; y: number } {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const skeleton = fSheet?.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null | undefined
    if (!fSheet || !canvas || !skeleton) return { x: clientX, y: clientY }
    const rect = canvas.getBoundingClientRect()
    const zoom = fSheet.getZoom() || 1
    const scroll = fSheet.getScrollState()
    const startColumn = scroll.sheetViewStartColumn ?? 0
    const startRow = scroll.sheetViewStartRow ?? 0
    const scrollX = (startColumn > 0 ? skeleton.columnWidthAccumulation[startColumn - 1] ?? 0 : 0) + (scroll.offsetX ?? 0)
    const scrollY = (startRow > 0 ? skeleton.rowHeightAccumulation[startRow - 1] ?? 0 : 0) + (scroll.offsetY ?? 0)
    const gridX = (clientX - rect.left) / zoom - skeleton.rowHeaderWidth + scrollX
    const gridY = (clientY - rect.top) / zoom - skeleton.columnHeaderHeight + scrollY
    return { x: Math.round(skeleton.rowHeaderWidth + Math.max(0, gridX)), y: Math.round(skeleton.columnHeaderHeight + Math.max(0, gridY)) }
  }

  // ------------------------------------------------------------------ changing

  /** Changes an object's spec (one undo step). */
  update(id: string, change: Partial<ObjectSpec> | ((spec: ObjectSpec, id: string) => ObjectSpec)): boolean {
    return this.updateMany([id], change)
  }

  updateMany(ids: string[], change: Partial<ObjectSpec> | ((spec: ObjectSpec, id: string) => ObjectSpec)): boolean {
    const drawings: ISheetFloatDom[] = []
    let unitId = ''
    for (const id of ids) {
      const ref = this.find(id)
      const drawing = ref && this.drawing(ref)
      if (!ref || !drawing) continue
      const next = typeof change === 'function' ? change(ref.spec, id) : ({ ...ref.spec, ...change } as ObjectSpec)
      const clean = readObject(next)
      if (!clean || JSON.stringify(clean) === JSON.stringify(ref.spec)) continue
      unitId = ref.unitId
      drawings.push({ ...drawing, data: payload(clean) })
    }
    if (!drawings.length) return false
    return this.commands.syncExecuteCommand(SetSheetDrawingCommand.id, { unitId, drawings })
  }

  /** Moves or resizes an object (one undo step). */
  setBox(id: string, patch: Partial<Box>): boolean {
    const ref = this.find(id)
    const drawing = ref && this.drawing(ref)
    const current = this.box(id)
    if (!ref || !drawing || !current) return false
    const box = { ...current, ...patch }
    box.width = Math.max(2, box.width)
    box.height = Math.max(2, box.height)
    const position = this.position(ref.unitId, ref.sheetId, box)
    position.transform.angle = drawing.transform?.angle ?? 0
    return this.commands.syncExecuteCommand(SetSheetDrawingCommand.id, { unitId: ref.unitId, drawings: [{ ...drawing, ...position }] })
  }

  /** Rotation in degrees clockwise (the drawing's own `transform.angle`). */
  rotation(id: string): number {
    const ref = this.find(id)
    return Math.round((ref && this.drawing(ref)?.transform?.angle) || 0)
  }

  rotate(id: string, degrees: number): boolean {
    const ref = this.find(id)
    const drawing = ref && this.drawing(ref)
    if (!ref || !drawing) return false
    const angle = ((Math.round(degrees) % 360) + 360) % 360
    if (angle === this.rotation(id)) return false
    return this.commands.syncExecuteCommand(SetSheetDrawingCommand.id, { unitId: ref.unitId, drawings: [{ ...drawing, transform: { ...drawing.transform, angle } }] })
  }

  /** Excel's Properties: '1' move and size with cells, '0' move but don't size, '2' don't move or size. */
  setAnchor(id: string, anchorType: AnchorType): boolean {
    const ref = this.find(id)
    const drawing = ref && this.drawing(ref)
    if (!ref || !drawing) return false
    return this.commands.syncExecuteCommand(SetSheetDrawingCommand.id, { unitId: ref.unitId, drawings: [{ ...drawing, anchorType }] })
  }

  arrange(id: string, how: Arrange): boolean {
    const ref = this.find(id)
    if (!ref) return false
    const arrangeType = { forward: ArrangeTypeEnum.forward, backward: ArrangeTypeEnum.backward, front: ArrangeTypeEnum.front, back: ArrangeTypeEnum.back }[how]
    const ok = this.commands.syncExecuteCommand(SetDrawingArrangeCommand.id, { unitId: ref.unitId, subUnitId: ref.sheetId, drawingIds: [id], arrangeType })
    this.bump()
    return ok
  }

  /** Z-order of a sheet's drawings, bottom first (all drawings, not just objects). */
  order(sheetId?: string): string[] {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return []
    return [...(this.drawingManager.getDrawingOrder(fWorkbook.getId(), sheetId ?? fWorkbook.getActiveSheet().getSheetId()) ?? [])]
  }

  remove(ids: string | string[]): boolean {
    const list = (Array.isArray(ids) ? ids : [ids]).map((id) => this.find(id)).filter((r): r is ObjectRef => !!r)
    if (!list.length) return false
    return this.commands.syncExecuteCommand(RemoveSheetDrawingCommand.id, {
      unitId: list[0].unitId,
      drawings: list.map((ref) => ({ unitId: ref.unitId, subUnitId: ref.sheetId, drawingId: ref.id, drawingType: DRAWING_TYPE_DOM })),
    })
  }

  duplicate(id: string): string | null {
    this.copy(id)
    return this.paste()[0] ?? null
  }

  // ------------------------------------------------------------------ clipboard

  copy(id?: string, cut = false): boolean {
    const ref = this.find(id ?? this.selectedId)
    const box = ref && this.box(ref.id)
    if (!ref || !box) return false
    this.clip = { unitId: ref.unitId, sheetId: ref.sheetId, items: [{ spec: structuredClone(ref.spec), box, anchorType: this.anchorType(ref.id), angle: this.rotation(ref.id) }] }
    if (cut) this.remove(ref.id)
    return true
  }

  hasClip = (): boolean => !!this.clip

  /** Pastes the copied objects into the active sheet: offset when pasting where the original still is. */
  paste(): string[] {
    const clip = this.clip
    const fWorkbook = this.api.getActiveWorkbook()
    if (!clip || !fWorkbook) return []
    const sheetId = fWorkbook.getActiveSheet().getSheetId()
    const sameSheet = clip.unitId === fWorkbook.getId() && clip.sheetId === sheetId
    const ids: string[] = []
    const names = this.names(fWorkbook.getId())
    for (const item of clip.items) {
      const offset = sameSheet ? 20 : 0
      const base = item.spec.name.replace(/\s+\d+$/, '')
      const spec = { ...structuredClone(item.spec), name: nextName(base, names) } as ObjectSpec
      names.push(spec.name)
      const id = this.insert(spec, { ...item.box, left: item.box.left + offset, top: item.box.top + offset }, { anchorType: item.anchorType, angle: item.angle })
      if (id) ids.push(id)
    }
    // Pasting again steps further, as Excel does.
    if (sameSheet) clip.items = clip.items.map((item) => ({ ...item, box: { ...item.box, left: item.box.left + 20, top: item.box.top + 20 } }))
    return ids
  }

  private onForeignCopy = (): void => {
    // Copying cells (or anything else) replaces the object on the clipboard, as on a real clipboard.
    if (!this.selectedId) this.clip = null
  }

  // ------------------------------------------------------------------ selection and panel

  getSelectedId = (): string | null => this.selectedId

  private setSelected(id: string | null): void {
    if (this.selectedId === id) return
    this.selectedId = id
    if (this.editingId && this.editingId !== id) this.editingId = null
    this.bump()
  }

  select(id: string): void {
    const ref = this.find(id)
    if (!ref) return
    this.drawingManager.focusDrawing([{ unitId: ref.unitId, subUnitId: ref.sheetId, drawingId: ref.id }])
    this.setSelected(id)
  }

  deselect(): void {
    this.drawingManager.focusDrawing(null)
    this.setSelected(null)
  }

  isPanelOpen = (): boolean => this.panelOpen

  /** The Format Shape / Format Control / Picture panel; it follows the selection while open. */
  openPanel(id?: string): void {
    if (id) this.select(id)
    this.panelOpen = true
    if (!this.panel) {
      this.panel = this.api.openSidebar({
        id: PANEL_SIDEBAR_ID,
        header: { title: 'Format Object' },
        children: { label: PANEL_COMPONENT_KEY },
        width: 320,
        onClose: () => {
          this.panel = null
          this.panelOpen = false
          this.bump()
        },
      })
    }
    this.bump()
  }

  closePanel(): void {
    const panel = this.panel
    this.panel = null
    this.panelOpen = false
    panel?.dispose()
  }

  // ------------------------------------------------------------------ text editing

  getEditingId = (): string | null => this.editingId

  editText(id: string | null): void {
    const ref = this.find(id)
    this.editingId = ref && ref.spec.type === 'shape' && ref.spec.text ? ref.id : null
    this.bump()
  }

  setText(id: string, text: string): boolean {
    return this.update(id, (spec) => (spec.type === 'shape' && spec.text ? { ...spec, text: { ...spec.text, text } } : spec))
  }

  // ------------------------------------------------------------------ controls

  getControlState(ref: ObjectRef): ControlState {
    if (ref.spec.type !== 'control') return { checked: 'unchecked', value: 0, items: [] }
    const siblings = ref.spec.kind === 'option' ? this.placed(ref.unitId, ref.sheetId) : []
    return controlState(this.workbook(ref.unitId), ref.sheetId, ref.id, ref.spec, siblings)
  }

  /** Writes a control's linked cell as an ordinary (undoable) cell edit. */
  private writeLink(ref: ObjectRef, text: string | undefined, value: number | boolean | null): boolean {
    const workbook = this.workbook(ref.unitId)
    const link = workbook && resolveRef(workbook, ref.sheetId, text)
    if (!link) return false
    const fSheet = this.api.getWorkbook(ref.unitId)?.getSheetBySheetId(link.sheet.getSheetId())
    const range = fSheet?.getRange(link.range.startRow, link.range.startColumn)
    if (!range) return false
    void range.setValue(cellOfValue(value) as never)
    this.bump()
    return true
  }

  /** Clicks a check box: TRUE/FALSE into the linked cell, or the stored state when it has none. */
  toggleCheckbox(id: string): boolean {
    const ref = this.find(id)
    if (!ref || ref.spec.type !== 'control' || ref.spec.kind !== 'checkbox') return false
    const next = this.getControlState(ref).checked !== 'checked'
    if (ref.spec.linkedCell) return this.writeLink(ref, ref.spec.linkedCell, next)
    return this.update(id, { checked: next ? 'checked' : 'unchecked' } as Partial<ControlSpec>)
  }

  /** Chooses an option button: its position in the group goes into the group's linked cell. */
  chooseOption(id: string): boolean {
    const ref = this.find(id)
    if (!ref || ref.spec.type !== 'control' || ref.spec.kind !== 'option') return false
    const group = optionGroups(this.placed(ref.unitId, ref.sheetId)).find((g) => g.members.includes(id))
    if (!group) return false
    if (group.linkedCell) return this.writeLink(ref, group.linkedCell, group.members.indexOf(id) + 1)
    return this.updateMany(group.members, (spec, member) => (spec.type === 'control' ? { ...spec, checked: member === id ? 'checked' : 'unchecked' } : spec))
  }

  /** Sets a scroll bar, spin button, combo or list box value (clamped), into the linked cell when there is one. */
  setValue(id: string, value: number): boolean {
    const ref = this.find(id)
    if (!ref || ref.spec.type !== 'control') return false
    const spec = ref.spec
    const next = spec.kind === 'scrollbar' || spec.kind === 'spinner' ? clampValue(spec, value) : Math.max(0, Math.round(value))
    if (spec.linkedCell) return this.writeLink(ref, spec.linkedCell, next)
    return this.update(id, { value: next } as Partial<ControlSpec>)
  }

  /** One step of a scroll bar or spin button (`pages` uses the page change). */
  step(id: string, direction: 1 | -1, pages = false): boolean {
    const ref = this.find(id)
    if (!ref || ref.spec.type !== 'control') return false
    const amount = pages ? ref.spec.page ?? 10 : ref.spec.step ?? 1
    return this.setValue(id, this.getControlState(ref).value + direction * amount)
  }

  registerAction(name: string, action: ButtonAction): IDisposable {
    this.actions.set(name.toLowerCase(), action)
    return { dispose: () => this.actions.delete(name.toLowerCase()) }
  }

  actionNames(): string[] {
    return [...this.actions.keys()]
  }

  /**
   * Runs a button's assigned action: an action registered under the macro
   * name, else a Univer command with that id. Excel's `[0]!Macro1` form is
   * read as `Macro1`. Returns whether something ran.
   */
  runButton(id: string): boolean {
    const ref = this.find(id)
    if (!ref || ref.spec.type !== 'control' && ref.spec.type !== 'shape') return false
    const macro = (ref.spec as { macro?: string }).macro?.replace(/^\[\d+\]!/, '').trim()
    if (!macro) {
      this.lastAction = { name: '', objectId: id, ran: false }
      return false
    }
    const action = this.actions.get(macro.toLowerCase())
    let ran = false
    if (action) {
      action({ objectId: id, unitId: ref.unitId, sheetId: ref.sheetId })
      ran = true
    } else if (this.commands.hasCommand(macro)) {
      void this.commands.executeCommand(macro)
      ran = true
    }
    this.lastAction = { name: macro, objectId: id, ran }
    return ran
  }

  // ------------------------------------------------------------------ linked pictures

  pictureLayout(unitId: string, sheetId: string, spec: PictureSpec) {
    const workbook = this.workbook(unitId)
    return workbook ? pictureLayout(this.univer.__getInjector(), workbook, sheetId, spec) : null
  }

  // ------------------------------------------------------------------ keys

  private onKeyDown = (event: KeyboardEvent): void => {
    if (this.inserting || this.editingId) return
    if (this.handlePasteKey(event)) return
    const id = this.selectedId
    if (!id || !this.find(id) || !this.keysBelongToGrid(event.target as HTMLElement | null)) return
    const mod = event.metaKey || event.ctrlKey
    const key = event.key.toLowerCase()
    let handled = true
    if ((event.key === 'Delete' || event.key === 'Backspace') && !mod && !event.altKey) this.remove(id)
    else if (mod && key === 'c' && !event.shiftKey) this.copy(id)
    else if (mod && key === 'x') this.copy(id, true)
    else if (mod && key === 'd') this.duplicate(id)
    else if (event.key === 'Escape') this.deselect()
    else handled = false
    if (!handled) return
    event.preventDefault()
    // Stop here so the grid does not also act on the cells under the selection.
    event.stopPropagation()
  }

  /** Ctrl/Cmd+V with an object on the clipboard pastes it (checked before Univer's own paste). */
  private handlePasteKey(event: KeyboardEvent): boolean {
    if (!this.clip || this.inserting || this.editingId) return false
    if (!(event.metaKey || event.ctrlKey) || event.key.toLowerCase() !== 'v' || event.shiftKey) return false
    if (!this.keysBelongToGrid(event.target as HTMLElement | null)) return false
    event.preventDefault()
    event.stopPropagation()
    this.paste()
    return true
  }

  private keysBelongToGrid(target: HTMLElement | null): boolean {
    if (!target || target === document.body || target.tagName === 'CANVAS') return true
    if (target.closest('.so-object')) return !target.isContentEditable && target.tagName !== 'INPUT' && target.tagName !== 'SELECT'
    if (target.dataset.uComp === 'editor') return !this.api.getActiveWorkbook()?.isCellEditing()
    return false
  }
}

function absolute(range: { startRow: number; endRow: number; startColumn: number; endColumn: number }): string {
  const a = `$${columnName(range.startColumn)}$${range.startRow + 1}`
  const b = `$${columnName(range.endColumn)}$${range.endRow + 1}`
  return a === b ? a : `${a}:${b}`
}
