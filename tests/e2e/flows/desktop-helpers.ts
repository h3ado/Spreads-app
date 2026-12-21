import type { Page } from '@playwright/test'

/**
 * A stand-in for the desktop shell's preload bridge (electron/preload.cjs `window.desktop`) for
 * pages that test the desktop-only UI in the browser, such as Home at start and its shell calls. It
 * answers like the shell with nothing on disk: Open is cancelled, saves report failure. Calls are
 * recorded in `window.__desktopCalls`. The real bridge and IPC are covered by `npm run desktop:smoke`.
 */
/** A file as the shell lists it for Home (src/app/files.ts DesktopHomeFile). */
export interface StubHomeFile { path: string; name: string; ext: string; folder: string; modified: number | null; size: number | null; exists: boolean }

/**
 * `welcome`: whether the shell shows Home at start; `showAtStart`: the "Show Home at start" box;
 * `home`: what home:list answers (Open from Home reads a small CSV for any listed path).
 */
export async function installDesktopStub(page: Page, options: { welcome?: boolean; showAtStart?: boolean; home?: { recent: StubHomeFile[]; folder: { path: string; name: string; display: string } | null; folderFiles: StubHomeFile[]; error?: string } } = {}): Promise<void> {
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
      home: {
        list: async (request: { recursive: boolean }) => { calls.push(['home.list', request.recursive]); return init.home ?? { recent: [], folder: null, folderFiles: [] } },
        chooseFolder: async () => { calls.push(['home.chooseFolder']); return null },
        open: async (request: { path: string }) => {
          calls.push(['home.open', request.path])
          const listed = [...(init.home?.recent ?? []), ...(init.home?.folderFiles ?? [])].find((f) => f.path === request.path && f.exists)
          return listed ? { path: listed.path, name: listed.name, data: new TextEncoder().encode('Region,Total\nNorth,42\n') } : null
        },
        reveal: async (request: { path: string }) => { calls.push(['home.reveal', request.path]); return true },
        forget: async (request: { path: string }) => {
          calls.push(['home.forget', request.path])
          if (init.home) init.home.recent = init.home.recent.filter((f) => f.path !== request.path)
          return true
        },
      },
      welcome: {
        state: async () => {
          // Asked once per window, as the shell answers.
          const show = !asked && init.welcome !== false
          asked = true
          return { show, showAtStart: init.showAtStart !== false }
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
