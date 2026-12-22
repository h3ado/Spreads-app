/**
 * View › New Window: the open workbook, as it is now, in a new browser window (or tab). The new
 * window asks the first one for the workbook over a BroadcastChannel named by a one-time key in
 * its address, so nothing is stored and there is no size limit. It is a copy: the two windows do
 * not share later changes (a shared workbook opened from its link in both does, through src/collab).
 */
import type { FUniver, IWorkbookData } from '@univerjs/presets'
import { type AppActions, documentOpener } from '../app/documents'

const PARAM = 'window'
const channelName = (key: string) => `spreads.window.${key}`

interface Offer {
  type: 'workbook'
  name: string
  data: Partial<IWorkbookData>
}

export function openWindowCopy(api: FUniver, notify: (text: string, type?: 'info' | 'warning' | 'error') => void): void {
  const workbook = api.getActiveWorkbook()
  if (!workbook || typeof BroadcastChannel === 'undefined') return void notify('This browser cannot open a second window of the workbook.', 'warning')
  const key = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`
  const channel = new BroadcastChannel(channelName(key))
  const name = document.title.replace(/^• /, '').replace(/ – Spreads$/, '') || 'Workbook'
  // Answer the new window once it has started, then stop listening (or after two minutes).
  const stop = setTimeout(() => channel.close(), 120_000)
  channel.onmessage = (event) => {
    if ((event.data as { type?: string } | null)?.type !== 'ready') return
    const data = JSON.parse(JSON.stringify(workbook.save())) as Partial<IWorkbookData>
    channel.postMessage({ type: 'workbook', name, data } satisfies Offer)
    clearTimeout(stop)
    setTimeout(() => channel.close(), 1_000)
  }
  const url = new URL(location.href)
  url.searchParams.set(PARAM, key)
  const opened = window.open(url.toString(), '_blank')
  if (!opened) {
    clearTimeout(stop)
    channel.close()
    notify('The browser blocked the new window. Allow pop-ups for this page and try again.', 'warning')
  }
}

/** In a window opened by `openWindowCopy`: fetches the workbook from the first window and shows it. */
export async function adoptWindowCopy(actions: () => AppActions | null): Promise<void> {
  if (typeof location === 'undefined' || typeof BroadcastChannel === 'undefined') return
  const url = new URL(location.href)
  const key = url.searchParams.get(PARAM)
  if (!key || !/^[a-z0-9]{6,40}$/.test(key)) return
  // The key is used once: a reload of this window starts an ordinary empty one.
  url.searchParams.delete(PARAM)
  history.replaceState(history.state, '', url.toString())
  const channel = new BroadcastChannel(channelName(key))
  const offer = await new Promise<Offer | null>((resolve) => {
    let tries = 0
    const ask = setInterval(() => {
      if (++tries > 40) {
        clearInterval(ask)
        resolve(null)
        return
      }
      channel.postMessage({ type: 'ready' })
    }, 250)
    channel.onmessage = (event) => {
      const message = event.data as Offer | null
      if (message?.type !== 'workbook' || !message.data) return
      clearInterval(ask)
      resolve(message)
    }
    channel.postMessage({ type: 'ready' })
  })
  channel.close()
  if (!offer) return
  // The shell registers its opener a moment after the grid starts.
  for (let i = 0; i < 100 && !(documentOpener() && actions()); i++) await new Promise((r) => setTimeout(r, 50))
  // A fresh id: the copy is its own document.
  const { id: _id, ...data } = offer.data
  void _id
  documentOpener()?.(data, offer.name, `Opened a copy of “${offer.name}” in this window`)
}
