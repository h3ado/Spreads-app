/**
 * The bar that asks before a workbook may do something on the user's behalf
 * (run its custom functions, call =AI(), refresh a changed data connection),
 * in the manner of Excel's "Enable Content" message bar. Plain DOM so any
 * feature can show one without React; one bar per key at a time.
 */
import './notice.css'

export interface NoticeOptions {
  /** One bar per key: showing the same key again replaces the text. */
  key: string
  message: string
  enableLabel: string
  onEnable(): void
  /** "Not now". */
  onLater?(): void
  laterLabel?: string
}

const open = new Map<string, HTMLElement>()

function container(): HTMLElement {
  let box = document.querySelector<HTMLElement>('.trust-notices')
  if (!box) {
    box = document.createElement('div')
    box.className = 'trust-notices'
    document.body.append(box)
  }
  return box
}

/** Shows (or updates) the bar for `key`. Returns a function that removes it. */
export function showNotice(options: NoticeOptions): () => void {
  if (typeof document === 'undefined') return () => {}
  hideNotice(options.key)
  const bar = document.createElement('div')
  bar.className = 'trust-notice'
  bar.dataset.notice = options.key
  bar.setAttribute('role', 'alert')
  const message = document.createElement('span')
  message.textContent = options.message
  const enable = document.createElement('button')
  enable.type = 'button'
  enable.className = 'trust-notice__enable'
  enable.textContent = options.enableLabel
  enable.onclick = () => {
    hideNotice(options.key)
    options.onEnable()
  }
  const later = document.createElement('button')
  later.type = 'button'
  later.textContent = options.laterLabel ?? 'Not now'
  later.onclick = () => {
    hideNotice(options.key)
    options.onLater?.()
  }
  bar.append(message, enable, later)
  container().append(bar)
  open.set(options.key, bar)
  return () => {
    if (open.get(options.key) === bar) hideNotice(options.key)
  }
}

export function hideNotice(key: string): void {
  open.get(key)?.remove()
  open.delete(key)
  const box = typeof document !== 'undefined' ? document.querySelector('.trust-notices') : null
  if (box && !box.childElementCount) box.remove()
}

export function noticeShown(key: string): boolean {
  return open.has(key)
}
