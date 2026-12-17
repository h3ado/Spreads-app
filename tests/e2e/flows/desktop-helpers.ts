import type { Page } from '@playwright/test'

/**
 * A stand-in for the desktop shell's preload bridge (electron/preload.cjs `window.desktop`) for
 * pages that test the desktop-only UI in the browser, such as the first-run welcome sheet. It
 * answers like the shell with nothing on disk: Open is cancelled, saves report failure. Calls are
 * recorded in `window.__desktopCalls`. The real bridge and IPC are covered by `npm run desktop:smoke`.
 */
export async function installDesktopStub(page: Page, options: { welcome?: boolean; showAtStart?: boolean } = {}): Promise<void> {
  await page.addInitScript((init) => {
    const calls: unknown[][] = []
    const w = window as unknown as Record<string, unknown>
    w.__desktopCalls = calls
    const off = () => () => undefined
    let asked = false
    w.desktop = {
      openFile: async () => { calls.push(['openFile']); return null },
      saveFileAs: async () => null,
      saveFile: async () => false,
      setDocumentState: () => undefined,
      setMenuCommands: () => undefined,
      onMenu: off,
      onMenuCommand: off,
      onOpenFile: off,
      onSaveRequest: off,
      onServerRestarted: off,
      welcome: {
        state: async () => {
          // Asked once per window, as the shell answers.
          const show = !asked && init.welcome !== false
          asked = true
          return { show, showAtStart: init.showAtStart === true }
        },
        setShowAtStart: async (show: boolean) => { calls.push(['setShowAtStart', show]); return true },
        openSettings: () => { calls.push(['openSettings']) },
        makeDefault: async () => {
          calls.push(['makeDefault'])
          return { ok: false, message: 'This is a development run, not the installed Spreads app, so it cannot be the default.' }
        },
      },
    }
  }, options)
}
