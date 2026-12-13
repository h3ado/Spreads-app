/**
 * Lazy part of data sheets: the controller and the grid overlay. Loaded the first
 * time a data sheet is created, shown or calculated.
 */
import type { FUniver } from '@univerjs/presets'
import { useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { DataController } from '../data/controller'
import { BigSheetController } from './controller'
import { DataSheetGrid } from './ui/DataSheetGrid'
import './ui/bigsheet.css'
import '../data/ui/data.css'

export { BigSheetController }

function Overlay({ controller }: { controller: BigSheetController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const active = controller.active()
  if (!active) return null
  return <DataSheetGrid key={`${active.unitId}|${active.sheetId}`} controller={controller} active={active} />
}

/**
 * Keeps a layer over the sheet canvas of the workbook in view (its box includes the
 * row and column headers), shown only while the active sheet is a data sheet.
 */
class OverlayHost {
  private readonly element = document.createElement('div')
  private readonly root: Root
  private observer: ResizeObserver | null = null
  private box: HTMLElement | null = null
  private frame = 0

  constructor(private readonly api: FUniver, private readonly controller: BigSheetController) {
    this.element.className = 'bs-host'
    this.root = createRoot(this.element)
    this.root.render(<Overlay controller={controller} />)
    window.addEventListener('resize', this.schedule)
  }

  schedule = (): void => {
    cancelAnimationFrame(this.frame)
    this.frame = requestAnimationFrame(() => this.place())
    // Background tabs get no animation frames.
    setTimeout(() => this.place(), 50)
  }

  private place(): void {
    const active = this.controller.active()
    const workbook = this.api.getActiveWorkbook()
    const canvas = workbook ? document.getElementById(`univer-sheet-main-canvas_${workbook.getId()}`) : null
    const box = canvas?.parentElement ?? null
    const host = box?.parentElement ?? null
    if (!active || !box || !host) {
      this.element.style.display = 'none'
      return
    }
    if (this.element.parentElement !== host) host.appendChild(this.element)
    if (this.box !== box) {
      this.observer?.disconnect()
      this.observer = new ResizeObserver(() => this.place())
      this.observer.observe(box)
      this.box = box
    }
    this.element.style.cssText = `display:block;left:${box.offsetLeft}px;top:${box.offsetTop}px;width:${box.offsetWidth}px;height:${box.offsetHeight}px`
  }

  dispose(): void {
    cancelAnimationFrame(this.frame)
    window.removeEventListener('resize', this.schedule)
    this.observer?.disconnect()
    this.root.unmount()
    this.element.remove()
  }
}

export function startBigsheet(api: FUniver, data: DataController): BigSheetController {
  const controller = new BigSheetController(api, data)
  const host = new OverlayHost(api, controller)
  const stop = controller.subscribe(host.schedule)
  host.schedule()
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    stop()
    host.dispose()
    dispose()
  }
  return controller
}
