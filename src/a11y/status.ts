/**
 * "Accessibility: Good to go / Investigate" in the status bar (Univer's footer,
 * next to the sheet tabs), as in Excel. Clicking it opens the checker panel.
 * The footer is Univer's; the button is re-attached if Univer re-renders it.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import type { A11yResult } from './model'
import { statusText } from './model'

export class StatusButton {
  private readonly button = document.createElement('button')
  private readonly disposables: IDisposable[] = []
  private visible = true
  private result: A11yResult | null = null
  private timer: ReturnType<typeof setInterval>

  constructor(api: FUniver, open: () => void) {
    this.button.type = 'button'
    this.button.className = 'a11y-status'
    this.button.title = 'Check Accessibility: open the list of issues'
    this.button.addEventListener('mousedown', (event) => event.preventDefault())
    this.button.addEventListener('click', () => open())
    this.render()
    const attach = () => this.attach()
    this.disposables.push(api.addEvent(api.Event.WorkbookCreated, attach), api.addEvent(api.Event.ActiveSheetChanged, attach))
    // Univer may re-render its footer (theme change, new workbook) without an event this can hear.
    this.timer = setInterval(attach, 2000)
    attach()
  }

  /** The footer row holding the sheet tabs and the zoom slider. */
  private host(): Element | null {
    return document.querySelector('[data-u-comp=slide-tab-bar]')?.closest('footer')?.firstElementChild ?? null
  }

  private attach(): void {
    const host = this.host()
    if (!this.visible || !host) {
      this.button.remove()
      return
    }
    // Right after the sheet tabs, before Univer's own status controls.
    const after = host.firstElementChild
    if (this.button.parentElement !== host || this.button.previousElementSibling !== after) after?.after(this.button)
  }

  private render(): void {
    const text = statusText(this.result)
    const investigate = !!this.result && (this.result.errors > 0 || this.result.warnings > 0)
    this.button.textContent = text
    this.button.classList.toggle('a11y-status--investigate', investigate)
    // The narrow status bar shows a mark instead of the words (a11y.css): it needs to know a clean result from "still checking".
    this.button.classList.toggle('a11y-status--good', !!this.result && !investigate)
    this.button.setAttribute('aria-label', investigate && this.result
      ? `${text}: ${this.result.errors} errors, ${this.result.warnings} warnings. Open Check Accessibility`
      : `${text}. Open Check Accessibility`)
  }

  update(result: A11yResult | null): void {
    this.result = result
    this.render()
    this.attach()
  }

  setVisible(visible: boolean): void {
    this.visible = visible
    this.attach()
  }

  text(): string {
    return this.button.isConnected ? this.button.textContent ?? '' : ''
  }

  dispose(): void {
    clearInterval(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.button.remove()
  }
}
