/**
 * Shapes, text boxes, form controls and linked pictures (src/objects/).
 * Called once on the UI thread after the grid starts.
 *
 * Loaded eagerly: the ribbon entries (Insert > Shapes / Text Box / Linked
 * Picture / Controls, and a Developer tab), the "Paste Linked Picture" cell
 * menu entry and a thin placeholder for object drawings. The controller,
 * frames and format panel are a separate chunk, loaded the first time they
 * are needed or when an opened workbook already has objects.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { columnName } from '../io/a1'
import { quoteSheetName } from '../whatif/refs'
import { CONTROL_KINDS, CONTROL_LABELS, type ControlKind, OBJECT_COMPONENT_KEY, SHAPE_KINDS, SHAPE_LABELS, type ShapeKind } from './model'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').ObjectsController

const DRAWING_RESOURCE = 'SHEET_DRAWING_PLUGIN'

const svgIcon = (...children: ReturnType<typeof createElement>[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
const p = (d: string, extra: Record<string, unknown> = {}) => createElement('path', { d, ...extra })

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'objects-shapes-icon': svgIcon(p('M1.5 8.5h6v6h-6z'), createElement('circle', { cx: 11, cy: 5, r: 3.5 }), p('M10 9.5l4.5 5h-9z')),
  'objects-textbox-icon': svgIcon(p('M1.5 2.5h13v11h-13z'), p('M4.5 5.5h7M8 5.5v6')),
  'objects-picture-icon': svgIcon(p('M1.5 4.5h3l1.5-2h4l1.5 2h3v9h-13z'), createElement('circle', { cx: 8, cy: 9, r: 2.6 })),
  'objects-controls-icon': svgIcon(p('M1.5 3.5h5v5h-5z'), p('M2.8 6l1.3 1.3 2-2.6'), p('M9 6h5.5'), createElement('circle', { cx: 4, cy: 12, r: 2.2 }), p('M9 12h5.5')),
  'objects-format-icon': svgIcon(p('M2 13.5l3-1 8-8-2-2-8 8z'), p('M10 3.5l2 2')),
}

let loader: (() => Promise<Controller | null>) | null = null

/** The objects controller, loading its chunk when needed (null before installObjects or after it is removed). */
export async function loadObjectsController(): Promise<Controller | null> {
  return loader ? loader() : null
}

export function installObjects(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univer, univerAPI } = engine
  const injector = univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null

  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) controller = runtime.startObjects(engine)
      return runtime
    })
    return loading.then(() => controller)
  }
  loader = load
  disposables.push({ dispose: () => { if (loader === load) loader = null } })
  const withController = (run: (c: Controller) => void) => {
    void load().then((c) => c && run(c))
  }

  // Univer mounts this for every object drawing; it is empty until the chunk arrives.
  const Frame = lazy(() => import('./runtime').then((runtime) => {
    void load()
    return { default: runtime.ObjectFrame as ComponentType<Record<string, unknown>> }
  }))
  const Host = (props: Record<string, unknown>) => createElement(Suspense, { fallback: null }, createElement(Frame, props))
  disposables.push(univerAPI.registerComponent(OBJECT_COMPONENT_KEY, Host))

  const icons = injector.get(IconManager)
  for (const [key, component] of Object.entries(ICONS)) disposables.push(icons.register(key, component))

  // The range most recently copied, for "Paste Linked Picture".
  let copied: string | null = null
  disposables.push(univerAPI.addEvent(univerAPI.Event.CommandExecuted, (command) => {
    if (command.id !== 'sheet.command.copy' && command.id !== 'univer.command.copy') return
    const fWorkbook = univerAPI.getActiveWorkbook()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fWorkbook || !range) return
    const a = `$${columnName(range.startColumn)}$${range.startRow + 1}`
    const b = `$${columnName(range.endColumn)}$${range.endRow + 1}`
    copied = `=${quoteSheetName(fWorkbook.getActiveSheet().getSheetName())}!${a === b ? a : `${a}:${b}`}`
  }))

  // ------------------------------------------------------------------ commands

  const commands = injector.get(ICommandService)
  const register = (id: string, run: () => void) => {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => { run(); return true } }))
    return id
  }
  const shapeCommand = (kind: ShapeKind) => register(`objects.insert-shape.${kind}`, () => withController((c) => c.beginInsertShape(kind)))
  const controlCommand = (kind: ControlKind) => register(`objects.insert-control.${kind}`, () => withController((c) => c.beginInsertControl(kind)))
  const shapes = SHAPE_KINDS.filter((k) => k !== 'textbox').map((kind) => [shapeCommand(kind), SHAPE_LABELS[kind]] as const)
  const textbox = shapeCommand('textbox')
  const controls = CONTROL_KINDS.map((kind) => [controlCommand(kind), CONTROL_LABELS[kind]] as const)
  const picture = register('objects.insert-linked-picture', () => withController((c) => c.insertLinkedPicture()))
  const pastePicture = register('objects.paste-linked-picture', () => withController((c) => {
    if (!copied) return
    const fWorkbook = univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const range = fWorkbook?.getActiveRange()?.getRange()
    const skeleton = fSheet?.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null | undefined
    if (!range || !skeleton?.columnWidthAccumulation) {
      c.insertLinkedPicture(copied)
      return
    }
    // At the active cell, the size of the source range (one undo step).
    const left = skeleton.rowHeaderWidth + (range.startColumn > 0 ? skeleton.columnWidthAccumulation[range.startColumn - 1] : 0)
    const top = skeleton.columnHeaderHeight + (range.startRow > 0 ? skeleton.rowHeightAccumulation[range.startRow - 1] : 0)
    c.insertLinkedPicture(copied, { left, top })
  }))
  const format = register('objects.format-panel', () => withController((c) => c.openPanel()))

  // ------------------------------------------------------------------ menus

  const button = (id: string, title: string, order: number, extra: Record<string, unknown> = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, ...extra }) },
  })
  const dropdown = (id: string, title: string, iconKey: string, tooltip: string, order: number, entries: ReadonlyArray<readonly [string, string]>) => {
    const children: Record<string, unknown> = {}
    entries.forEach(([commandId, label], i) => Object.assign(children, button(commandId, label, i)))
    return { [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon: iconKey, title, tooltip }), ...children } }
  }
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.insert': {
      // Insert › Illustrations and Controls, as in Excel (Univer's Image stays in its Media group).
      'ribbon.insert.illustrations': {
        order: 0.5,
        title: 'Illustrations',
        ...dropdown('objects.menu.shapes', 'Shapes', 'objects-shapes-icon', 'Pick a shape, then drag on the sheet to draw it', 30, shapes),
        ...button(textbox, 'Text Box', 31, { icon: 'objects-textbox-icon', tooltip: 'Drag on the sheet to draw a text box' }),
        ...button(picture, 'Linked Picture', 32, { icon: 'objects-picture-icon', tooltip: 'A live picture of the selected cells (Excel\'s camera)' }),
      },
      'ribbon.insert.controls': {
        order: 1.5,
        title: 'Controls',
        ...dropdown('objects.menu.controls', 'Controls', 'objects-controls-icon', 'Form controls linked to cells', 33, controls),
      },
    },
  })
  menus.mergeMenu({
    ribbon: {
      'ribbon.developer': {
        order: 6,
        title: 'Developer',
        'ribbon.developer.controls': {
          order: 0,
          title: 'Controls',
          ...dropdown('objects.menu.controls.developer', 'Insert', 'objects-controls-icon', 'Insert a form control', 0, controls),
          ...button(format, 'Properties', 1, { icon: 'objects-format-icon', tooltip: 'Format the selected shape, control or picture' }),
        },
      },
    },
  })
  menus.mergeMenu({
    'contextMenu.mainArea': {
      'contextMenu.others': {
        ...button(pastePicture, 'Paste Linked Picture', 40, { icon: 'objects-picture-icon', tooltip: 'Paste the copied cells as a live picture' }),
      },
    },
  })

  // A workbook opened from a file may already contain objects: load the implementation straight away.
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, ({ workbook }) => {
    const resources = workbook.getWorkbook().getSnapshot().resources ?? []
    const drawings = resources.find((resource) => resource.name === DRAWING_RESOURCE)?.data ?? ''
    if (drawings.includes(`"componentKey":"${OBJECT_COMPONENT_KEY}"`)) void load()
  }))

  if (import.meta.env.DEV) (window as unknown as { __objectsReady?: () => Promise<Controller | null> }).__objectsReady = load

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
