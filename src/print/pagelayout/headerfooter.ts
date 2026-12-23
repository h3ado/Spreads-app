/**
 * Headers and footers edited on the page, as in Excel: each has a left, centre and right section,
 * a real button over its place on the paper. Opened, a section shows its `&` codes in a box with
 * the code buttons of Page Setup beside it; Enter or leaving it saves (one undo step), Alt+Enter
 * or Shift+Enter starts a new line, Tab goes to the next section and Esc leaves it as it was.
 */
import { HF_CODES, joinSections, splitSections } from '../headerfooter'
import type { HeaderFooter, PrintSettings } from '../model'

export type Band = 'header' | 'footer'
export type Section = 'left' | 'center' | 'right'
export const SECTIONS: readonly Section[] = ['left', 'center', 'right']

/** The setting that holds the header or footer of a page (first, even and other pages can differ). */
export function hfKey(settings: PrintSettings, band: Band, pageOfSheet: number, pageNumber: number): 'oddHeader' | 'oddFooter' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter' {
  const hf = settings.headerFooter
  const which = hf?.differentFirst && pageOfSheet === 0 ? 'first' : hf?.differentOddEven && pageNumber % 2 === 0 ? 'even' : 'odd'
  return `${which}${band === 'header' ? 'Header' : 'Footer'}`
}

/** The settings with one section's code text changed. */
export function withSection(settings: PrintSettings, key: ReturnType<typeof hfKey>, section: Section, text: string): PrintSettings {
  const parts = { ...splitSections(settings.headerFooter?.[key]), [section]: text }
  const headerFooter: HeaderFooter = { ...settings.headerFooter, [key]: joinSections(parts.left, parts.center, parts.right) || undefined }
  return { ...settings, headerFooter }
}

export interface EditorRequest {
  /** Where the box goes (the page's layer) and its place there, pixels. */
  host: HTMLElement
  left: number
  top: number
  width: number
  height: number
  band: Band
  section: Section
  text: string
  fontSize: number
  save(text: string): void
  /** Closed: saved or not. `next` is where Tab goes. */
  closed(next: 1 | -1 | 0): void
}

export class SectionEditor {
  private readonly box = document.createElement('div')
  private readonly input = document.createElement('textarea')
  private done = false

  constructor(private readonly request: EditorRequest) {
    const { box, input } = this
    const name = `${request.section === 'center' ? 'Centre' : request.section === 'left' ? 'Left' : 'Right'} ${request.band}`
    box.className = `pl-hfedit pl-hfedit--${request.band}`
    box.style.cssText = `left:${request.left}px;top:${request.top}px;width:${request.width}px`
    input.className = 'pl-hfedit__text'
    input.setAttribute('aria-label', name)
    input.value = request.text
    input.rows = Math.max(1, request.text.split('\n').length)
    input.spellcheck = false
    input.style.cssText = `text-align:${request.section};font-size:${request.fontSize}px;min-height:${request.height}px`
    const codes = document.createElement('div')
    codes.className = 'pl-hfedit__codes'
    codes.setAttribute('role', 'toolbar')
    codes.setAttribute('aria-label', 'Insert')
    for (const { label, code, title } of HF_CODES) {
      const button = document.createElement('button')
      button.type = 'button'
      button.textContent = label
      button.title = title
      button.setAttribute('aria-label', title)
      button.addEventListener('click', () => {
        input.setRangeText(code, input.selectionStart, input.selectionEnd, 'end')
        input.focus()
      })
      codes.append(button)
    }
    box.append(...(request.band === 'header' ? [input, codes] : [codes, input]))
    // The page behind must not take these, nor the grid the keys.
    for (const type of ['pointerdown', 'mousedown', 'dblclick', 'contextmenu'] as const) box.addEventListener(type, (event) => event.stopPropagation())
    codes.addEventListener('mousedown', (event) => event.preventDefault())
    const fit = () => { input.rows = Math.max(1, input.value.split('\n').length) }
    input.addEventListener('input', fit)
    input.addEventListener('keydown', (event) => {
      event.stopPropagation()
      if (event.isComposing) return
      if (event.key === 'Escape') this.finish(false)
      else if (event.key === 'Enter' && !event.altKey && !event.shiftKey) this.finish(true)
      else if (event.key === 'Enter' && event.altKey) {
        input.setRangeText('\n', input.selectionStart, input.selectionEnd, 'end')
        fit()
      } else if (event.key === 'Tab') this.finish(true, event.shiftKey ? -1 : 1)
      else return
      event.preventDefault()
    })
    box.addEventListener('focusout', (event) => {
      if (!box.contains(event.relatedTarget as Node | null)) this.finish(true)
    })
    request.host.append(box)
    input.focus()
    input.select()
  }

  finish(save: boolean, next: 1 | -1 | 0 = 0): void {
    if (this.done) return
    this.done = true
    const text = this.input.value
    this.box.remove()
    if (save && text !== this.request.text) this.request.save(text)
    this.request.closed(next)
  }
}
