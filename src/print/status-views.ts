/**
 * Page views in the status bar, beside the zoom slider, as in Excel: Normal, Page Break Preview
 * and Page Setup…. The footer is Univer's (like the Accessibility status, src/a11y/status.ts), so
 * the group is re-attached if Univer re-renders it. The pressed button follows the sheet's view.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { iconDom, loadAllArt } from '../icons'
import './status-views.css'

type View = 'normal' | 'preview'

export interface StatusViewsDeps {
  view(): View | null
  setView(view: View): void
  pageSetup(): void
}

const BUTTONS: Array<{ id: View | 'setup'; label: string; title: string; icon: string }> = [
  { id: 'normal', label: 'Normal', title: 'Normal view', icon: 'wb-views-icon' },
  // Excel's order: Normal, Page Layout, Page Break Preview. Page Layout opens the pages as they print.
  { id: 'setup', label: 'Page Layout', title: 'Page Layout: see the sheet page by page, with margins, headers and footers', icon: 'print-setup-icon' },
  { id: 'preview', label: 'Page Break Preview', title: 'Page Break Preview: show where pages break; drag a break to move it', icon: 'print-breakview-icon' },
]

export class StatusViews {
  private readonly group = document.createElement('div')
  private readonly buttons = new Map<string, HTMLButtonElement>()
  private readonly disposables: IDisposable[] = []
  private readonly timer: ReturnType<typeof setInterval>

  constructor(api: FUniver, private readonly deps: StatusViewsDeps) {
    this.group.className = 'sa-status-views'
    this.group.setAttribute('role', 'group')
    this.group.setAttribute('aria-label', 'Page views')
    for (const spec of BUTTONS) {
      const button = document.createElement('button')
      button.type = 'button'
      button.className = 'sa-status-views__button'
      button.title = spec.title
      button.setAttribute('aria-label', spec.label)
      if (spec.id !== 'setup') button.setAttribute('aria-pressed', 'false')
      // Keep focus (and the selection) in the grid, like Univer's own footer controls.
      button.addEventListener('mousedown', (event) => event.preventDefault())
      button.addEventListener('click', () => {
        if (spec.id === 'setup') deps.pageSetup()
        else deps.setView(spec.id)
        this.sync()
      })
      this.buttons.set(spec.id, button)
      this.group.append(button)
    }
    this.drawIcons()
    // The page icons are in the lazily loaded part of the icon kit.
    void loadAllArt().then(() => this.drawIcons(), () => undefined)
    const attach = () => this.attach()
    this.disposables.push(
      api.addEvent(api.Event.WorkbookCreated, attach),
      api.addEvent(api.Event.ActiveSheetChanged, attach),
      api.addEvent(api.Event.CommandExecuted, ({ id }) => { if (id.startsWith('print.view')) this.sync() }),
    )
    // Univer may re-render its footer without an event this can hear.
    this.timer = setInterval(attach, 2000)
    attach()
  }

  private drawIcons(): void {
    for (const spec of BUTTONS) {
      const button = this.buttons.get(spec.id)!
      const svg = iconDom(spec.icon, 16)
      if (svg) button.replaceChildren(svg)
      else if (!button.firstChild) button.textContent = spec.label.slice(0, 1)
    }
  }

  /**
   * Just before Univer's gridlines toggle and zoom controls: the outermost wrapper of the gridlines
   * button (or of the zoom out button) inside the footer row, so the group is a sibling, not a child.
   */
  private attach(): void {
    const footer = document.querySelector('[data-u-comp=slide-tab-bar]')?.closest('footer')
    const target = footer?.querySelector('[aria-label="Toggle Gridlines"], [aria-label="Zoom out"]')
    if (!footer || !target) {
      this.group.remove()
      return
    }
    // Climb to the ancestor whose parent also holds the zoom slider: that parent is the row.
    let anchor: Element = target
    const zoom = footer.querySelector('[aria-label="Zoom out"]')
    while (anchor.parentElement && anchor.parentElement !== footer && !(zoom && anchor.parentElement.contains(zoom) && anchor !== zoom && !anchor.contains(zoom))) {
      anchor = anchor.parentElement
    }
    if (anchor.contains(zoom ?? null) && anchor !== target) anchor = target.closest('div, span') ?? target
    if (this.group.nextElementSibling !== anchor) anchor.before(this.group)
    this.sync()
  }

  private sync(): void {
    const view = this.deps.view() ?? 'normal'
    for (const id of ['normal', 'preview'] as const) {
      const button = this.buttons.get(id)!
      const on = view === id
      button.setAttribute('aria-pressed', String(on))
      button.classList.toggle('sa-status-views__button--on', on)
    }
  }

  dispose(): void {
    clearInterval(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.group.remove()
  }
}
