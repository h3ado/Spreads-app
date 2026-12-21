import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import * as polish from '../../electron/mac-polish.cjs'
import * as defaultApp from '../../electron/default-app.cjs'
import { helpNavigation } from '../../electron/help-window.cjs'
import * as settingsWindow from '../../electron/settings-window.cjs'
import { collectLicences, licenceOf, licencePage, urlOf } from '../../scripts/lib/licenses.mjs'

/** The Mac polish of the desktop shell (docs/standalone-app-plan.md S3). desktop:smoke drives the real windows. */

const display = (x: number, y: number, width: number, height: number) => ({ workArea: { x, y, width, height } })
const saved = (x: number, y: number, width: number, height: number, extra: Partial<{ maximized: boolean; fullScreen: boolean }> = {}) => ({ x, y, width, height, maximized: false, fullScreen: false, ...extra })

describe('window state', () => {
  const laptop = display(0, 25, 1512, 919)
  const external = display(1512, -200, 2560, 1415)

  it('keeps a window that fits where it was', () => {
    expect(polish.clampWindowState(saved(100, 80, 1200, 800), [laptop])).toEqual(saved(100, 80, 1200, 800))
    expect(polish.clampWindowState(saved(1700, 0, 1600, 1000, { maximized: true }), [laptop, external])).toEqual(saved(1700, 0, 1600, 1000, { maximized: true }))
  })

  it('moves a window from an unplugged display to the middle of the primary one', () => {
    expect(polish.clampWindowState(saved(1700, 0, 1600, 1000), [laptop])).toEqual(saved(0, 25, 1512, 919))
    expect(polish.clampWindowState(saved(3000, 100, 800, 600), [laptop])).toEqual(saved(356, 185, 800, 600))
  })

  it('shrinks a window larger than its display and pulls one hanging off an edge back inside', () => {
    expect(polish.clampWindowState(saved(-50, 0, 3000, 2000), [laptop])).toEqual(saved(0, 25, 1512, 919))
    expect(polish.clampWindowState(saved(1000, 500, 800, 600), [laptop])).toEqual(saved(712, 344, 800, 600))
  })

  it('a window barely on a display (title bar unreachable) is recentred', () => {
    expect(polish.clampWindowState(saved(1450, 880, 800, 600), [laptop])).toEqual(saved(356, 185, 800, 600))
  })

  it('never goes below the minimum size unless the display is smaller', () => {
    expect(polish.clampWindowState(saved(10, 30, 300, 200), [laptop])).toEqual(saved(10, 30, 720, 480))
    expect(polish.clampWindowState(saved(0, 0, 900, 900), [display(0, 0, 640, 400)])).toEqual(saved(0, 0, 640, 400))
  })

  it('keeps the maximised and full-screen flags', () => {
    expect(polish.clampWindowState(saved(0, 25, 1000, 700, { fullScreen: true }), [laptop])?.fullScreen).toBe(true)
  })

  it('nothing saved or no displays: nothing to restore', () => {
    expect(polish.clampWindowState(null, [laptop])).toBeNull()
    expect(polish.clampWindowState(saved(0, 0, 800, 600), [])).toBeNull()
  })

  it('reads the file defensively and writes it back the same', () => {
    expect(polish.parseWindowState(null)).toEqual([])
    expect(polish.parseWindowState({ windows: 'x' })).toEqual([])
    const parsed = polish.parseWindowState({ windows: [saved(1.4, 2.6, 800, 600, { maximized: true }), null, { x: 'a' }, saved(0, 0, 50, 50), saved(0, 0, 800, 600, { fullScreen: 'yes' as never })] })
    expect(parsed).toEqual([saved(1, 3, 800, 600, { maximized: true }), null, null, null, saved(0, 0, 800, 600)])
    expect(polish.parseWindowState(JSON.parse(JSON.stringify(polish.serializeWindowState(parsed))))).toEqual(parsed)
    expect(polish.parseWindowState({ windows: Array.from({ length: 20 }, () => saved(0, 0, 800, 600)) })).toHaveLength(polish.MAX_SLOTS)
  })

  it('a new window takes the lowest free slot', () => {
    expect(polish.freeSlot([])).toBe(0)
    expect(polish.freeSlot([0, 1, 3])).toBe(2)
    expect(polish.freeSlot([1])).toBe(0)
  })
})

describe('About panel', () => {
  const versions = { electron: '45.6.1', chrome: '156.0', node: '24.23.0' }

  it('reads the commit from build-info.json, the environment, or says dev', () => {
    expect(polish.parseBuildInfo(undefined)).toEqual({ commit: 'dev', builtAt: null })
    expect(polish.parseBuildInfo({ commit: 'not a commit' })).toEqual({ commit: 'dev', builtAt: null })
    expect(polish.parseBuildInfo({ commit: '18f408fabc', builtAt: '2026-12-16T10:00:00Z' })).toEqual({ commit: '18f408fabc', builtAt: '2026-12-16T10:00:00.000Z' })
    expect(polish.parseBuildInfo({ commit: '18f408fabc-dirty', builtAt: 'yesterday' })).toEqual({ commit: '18f408fabc-dirty', builtAt: null })
    expect(polish.parseBuildInfo({ commit: '18f408fabc' }, 'abcdef1234')).toEqual({ commit: 'abcdef1234', builtAt: null })
    expect(polish.buildInfoCandidates('/App/Resources/app.asar')).toEqual(['/App/Resources/app.asar/build-info.json', '/App/Resources/app.asar/electron/build-info.json'])
  })

  it('name, version, build, "Personal use" and where the licences are', () => {
    const dev = polish.aboutPanelOptions({ name: 'Spreads', version: '0.1.0', commit: 'dev', versions })
    expect(dev).toMatchObject({ applicationName: 'Spreads', applicationVersion: '0.1.0', version: 'dev build', copyright: 'Personal use' })
    expect(dev.credits).toMatch(/Electron 45\.6\.1 · Chromium 156\.0 · Node 24\.23\.0/)
    expect(dev.credits).toMatch(/Help › Open-Source Licences…/)
    expect(dev.credits).toMatch(/never checks the network/)
    const built = polish.aboutPanelOptions({ name: 'Spreads', version: '0.2.0', commit: '0123456789abcdef0123', builtAt: '2026-12-16T10:00:00.000Z', versions })
    expect(built.version).toBe('build 0123456789ab')
    expect(built.credits).toMatch(/Built 2026-12-16\./)
  })
})

describe('Dock menu', () => {
  it('New Window, then up to ten recent files by name', () => {
    const newWindow = vi.fn()
    const open = vi.fn()
    const recent = Array.from({ length: 12 }, (_, i) => `/Users/me/Documents/book-${i}.sheet`)
    const items = polish.dockMenuTemplate(recent, { newWindow, open })
    expect(items[0]).toMatchObject({ label: 'New Window' })
    expect(items[1]).toMatchObject({ type: 'separator' })
    expect(items.slice(2).map((i) => i.label)).toEqual(recent.slice(0, polish.DOCK_RECENT).map((f) => f.split('/').pop()))
    ;(items[0] as { click(): void }).click()
    ;(items[3] as { click(): void }).click()
    expect(newWindow).toHaveBeenCalledTimes(1)
    expect(open).toHaveBeenCalledWith('/Users/me/Documents/book-1.sheet')
    expect(polish.dockMenuTemplate([], { newWindow, open }).map((i) => i.label)).toEqual(['New Window'])
  })
})

describe('Home at start (welcome.json)', () => {
  const show = (state: unknown, firstWindow = true, hasFiles = false, shownThisLaunch = false) => polish.shouldShowWelcome(polish.parseWelcome(state), { firstWindow, hasFiles, shownThisLaunch })
  it('shows in the first window of a launch, without a file, unless turned off', () => {
    expect(show(null)).toBe(true)
    // The old welcome sheet's file (Show this at start off): Home still shows, it is on by default.
    expect(show({ seen: true, showAtStart: false })).toBe(true)
    expect(show({ seen: true, homeAtStart: false })).toBe(false)
    expect(show({ seen: false, homeAtStart: false })).toBe(true)
    expect(show({ seen: true, homeAtStart: true })).toBe(true)
    expect(show(null, false)).toBe(false)
    expect(show(null, true, true)).toBe(false)
    expect(show({ seen: true, homeAtStart: true }, true, false, true)).toBe(false)
    expect(polish.parseWelcome({ seen: 'yes', homeAtStart: 0 })).toEqual({ seen: false, showAtStart: true })
    expect(polish.serializeWelcome({ seen: true, showAtStart: false })).toEqual({ seen: true, homeAtStart: false })
    expect(polish.parseWelcome(polish.serializeWelcome({ seen: true, showAtStart: false }))).toEqual({ seen: true, showAtStart: false })
  })
})

describe('Make Spreads the default app for .sheet files', () => {
  const packed = { platform: 'darwin', packaged: true, exePath: '/Applications/Spreads.app/Contents/MacOS/Spreads', bundleId: 'local.spreadsheet.desktop' }

  it('plans lsregister for the bundle, then Launch Services for the .sheet type only', () => {
    const plan = defaultApp.defaultAppPlan(packed)
    expect(plan).toMatchObject({ ok: true, bundle: '/Applications/Spreads.app' })
    if (!plan.ok) throw new Error('no plan')
    expect(plan.commands[0]).toEqual({ file: defaultApp.LSREGISTER, args: ['-f', '/Applications/Spreads.app'] })
    expect(plan.commands[1].file).toBe('/usr/bin/osascript')
    expect(plan.commands[1].args.slice(0, 3)).toEqual(['-l', 'JavaScript', '-e'])
    const script = plan.commands[1].args[3]
    expect(script).toContain('$("public.filename-extension"), $("sheet")')
    expect(script).toContain('LSSetDefaultRoleHandlerForContentType($(uti), 4294967295, $("local.spreadsheet.desktop"))')
    expect(script).toContain('LSCopyDefaultRoleHandlerForContentType')
    // Excel and CSV are never touched; no other call can widen it.
    expect(JSON.stringify(plan)).not.toMatch(/xlsx|xlsm|csv|tsv|ods|parquet|public\.comma/i)
    expect(defaultApp.EXTENSION).toBe('sheet')
    expect(defaultApp.launchServicesScript('x.y', { readOnly: true })).not.toContain('LSSetDefault')
    expect(() => defaultApp.launchServicesScript('x"); evil("')).toThrow()
  })

  it('refuses development runs, other systems and a missing bundle, with the Finder steps', () => {
    expect(defaultApp.defaultAppPlan({ ...packed, packaged: false })).toMatchObject({ ok: false, reason: expect.stringMatching(/development run.*Get Info.*Change All/) })
    expect(defaultApp.defaultAppPlan({ ...packed, platform: 'win32' })).toMatchObject({ ok: false })
    expect(defaultApp.defaultAppPlan({ ...packed, exePath: '/usr/local/bin/spreads' })).toMatchObject({ ok: false, reason: expect.stringMatching(/Get Info/) })
    expect(defaultApp.defaultAppPlan({ ...packed, exePath: '/x/node_modules/electron/dist/Electron.app/Contents/MacOS/Electron' })).toMatchObject({ ok: false })
    expect(defaultApp.bundleOf('/A/Spreads.app/Contents/MacOS/Spreads')).toBe('/A/Spreads.app')
  })

  it('runs the two commands (mocked) and believes only the read-back', async () => {
    const calls: Array<[string, string[]]> = []
    const run = (answer: string) => vi.fn(async (file: string, args: string[]) => {
      calls.push([file, args])
      return file.endsWith('osascript') ? answer : ''
    })
    const ok = await defaultApp.makeDefaultForSheet(packed, run('{"uti":"dyn.age81g4dfqz4a","status":0,"handler":"local.spreadsheet.desktop"}\n'))
    expect(ok).toEqual({ ok: true, message: expect.stringMatching(/now opens \.sheet files.*Excel and CSV files keep/) })
    expect(calls.map(([file]) => file)).toEqual([defaultApp.LSREGISTER, '/usr/bin/osascript'])
    expect(await defaultApp.makeDefaultForSheet(packed, run('{"uti":"dyn.x","status":-10814,"handler":"com.apple.TextEdit"}'))).toMatchObject({ ok: false, message: expect.stringMatching(/did not accept.*Get Info/) })
    expect(await defaultApp.makeDefaultForSheet(packed, vi.fn(async () => { throw new Error('osascript failed') }))).toMatchObject({ ok: false, message: expect.stringMatching(/Get Info/) })
    const never = vi.fn()
    expect(await defaultApp.makeDefaultForSheet({ ...packed, packaged: false }, never)).toMatchObject({ ok: false })
    expect(never).not.toHaveBeenCalled()
  })

  it('Settings › General asks the shell only for the Settings window', async () => {
    const settingsUrl = 'file:///Applications/Spreads.app/Contents/Resources/app/electron/settings/settings.html'
    const makeDefault = vi.fn(async () => ({ ok: false, cancelled: true, message: 'Nothing was changed.' }))
    const handlers = settingsWindow.createSettingsHandlers({ store: () => { throw new Error('not read') }, server: () => null, restartServer: async () => ({ lan: false }), target: () => ({ settingsId: 7, settingsUrl }), makeDefault })
    const mainFrame = { url: settingsUrl }
    expect(await handlers['settings:make-default']({ sender: { id: 3, mainFrame }, senderFrame: mainFrame })).toEqual({ ok: false, message: 'Not allowed.' })
    expect(makeDefault).not.toHaveBeenCalled()
    expect(await handlers['settings:make-default']({ sender: { id: 7, mainFrame }, senderFrame: mainFrame })).toEqual({ ok: true, message: 'Nothing was changed.' })
    expect(makeDefault).toHaveBeenCalledTimes(1)
  })
})

describe('help window navigation', () => {
  const folder = 'file:///Applications/Spreads.app/Contents/Resources/app.asar/electron/help/'
  it('stays on its own pages and sends web links to the default browser', () => {
    expect(helpNavigation(`${folder}help.html#keys`, folder)).toEqual({ action: 'allow' })
    expect(helpNavigation(`${folder}licenses.html`, folder)).toEqual({ action: 'allow' })
    expect(helpNavigation(`${folder}../settings/settings.html`, folder)).toEqual({ action: 'deny' })
    expect(helpNavigation('file:///etc/passwd', folder)).toEqual({ action: 'deny' })
    expect(helpNavigation('https://univer.ai/', folder)).toEqual({ action: 'external', url: 'https://univer.ai/' })
    expect(helpNavigation('javascript:alert(1)', folder)).toEqual({ action: 'deny' })
    expect(helpNavigation('https://user:pw@example.com/', folder)).toEqual({ action: 'deny' })
  })

  it('the help and licence pages are static: strict CSP, no scripts, no remote resources', () => {
    for (const page of ['help.html', 'licenses.html']) {
      const html = readFileSync(join(__dirname, '../../electron/help', page), 'utf8')
      expect(/Content-Security-Policy" content="([^"]+)"/.exec(html)![1]).toMatch(/^default-src 'none'; style-src 'self';/)
      expect(html).not.toMatch(/<script|\son[a-z]+=|style="/)
      expect(html).not.toMatch(/(src)="(https?:)?\/\//)
    }
  })
})

describe('open-source licences page', () => {
  it('reads licence fields in their old and new forms and makes https links', () => {
    expect(licenceOf({ license: 'MIT' })).toBe('MIT')
    expect(licenceOf({ license: { type: 'BSD-3-Clause' } })).toBe('BSD-3-Clause')
    expect(licenceOf({ licenses: [{ type: 'MIT' }, { type: 'Apache-2.0' }] })).toBe('(MIT OR Apache-2.0)')
    expect(licenceOf({})).toMatch(/Not stated/)
    expect(urlOf({ homepage: 'https://sheetjs.com/' })).toBe('https://sheetjs.com/')
    expect(urlOf({ repository: { url: 'git+https://github.com/lovasoa/highs-js.git' } })).toBe('https://github.com/lovasoa/highs-js')
    expect(urlOf({ repository: 'git@github.com:a/b.git' })).toBe('https://github.com/a/b')
    expect(urlOf({ repository: 'github:a/b' })).toBe('https://github.com/a/b')
    expect(urlOf({ repository: 'a/b' })).toBe('https://github.com/a/b')
    expect(urlOf({ homepage: 'javascript:alert(1)' })).toBeNull()
  })

  it('walks dependencies the way Node resolves them, nested copies included', () => {
    const tree: Record<string, object> = {
      '/p/node_modules/app-dep': { version: '1.0.0', license: 'MIT', dependencies: { shared: '^1', nested: '1' } },
      '/p/node_modules/shared': { version: '1.2.0', license: 'ISC', dependencies: {} },
      '/p/node_modules/nested': { version: '2.0.0', license: 'Apache-2.0', dependencies: { shared: '^2' } },
      '/p/node_modules/nested/node_modules/shared': { version: '2.1.0', license: 'BSD-2-Clause' },
      '/p/node_modules/@scope/pkg': { version: '0.1.0', license: { type: 'MIT' }, optionalDependencies: { shared: '*' } },
      '/p/node_modules/electron': { version: '45.6.1', license: 'MIT', dependencies: { '@electron/get': '*' } },
      '/p/node_modules/@electron/get': { version: '3.0.0', license: 'MIT' },
    }
    const read = (dir: string) => (tree[dir] as never) ?? null
    const list = collectLicences('/p', ['app-dep', '@scope/pkg', 'electron', 'missing'], read, { leaves: ['electron'] })
    expect(list.map((p) => `${p.name}@${p.version} ${p.license}`)).toEqual([
      '@scope/pkg@0.1.0 MIT',
      'app-dep@1.0.0 MIT',
      'electron@45.6.1 MIT',
      'nested@2.0.0 Apache-2.0',
      'shared@1.2.0 ISC',
      'shared@2.1.0 BSD-2-Clause',
    ])
  })

  it('writes an escaped, static page with a licence summary', () => {
    const html = licencePage([
      { name: 'a<b>', version: '1.0.0', license: 'MIT', url: 'https://example.com/?a=1&b="2"' },
      { name: 'c', version: '2.0.0', license: 'MIT', url: null },
      { name: 'd', version: '3.0.0', license: 'ISC', url: null },
    ], { appName: 'Spreads' })
    expect(html).toContain('<strong>3 packages:</strong> MIT (2), ISC (1).')
    expect(html).toContain('<a href="https://example.com/?a=1&amp;b=&quot;2&quot;">a&lt;b&gt;</a>')
    expect(html).toContain('<tr><th scope="row">c</th><td>2.0.0</td><td>MIT</td></tr>')
    expect(html).not.toMatch(/<script/)
  })

  it('the committed page lists every package the app ships (rerun scripts/desktop-licenses.mjs after changing dependencies)', () => {
    const html = readFileSync(join(__dirname, '../../electron/help/licenses.html'), 'utf8')
    const pkg = JSON.parse(readFileSync(join(__dirname, '../../package.json'), 'utf8'))
    for (const name of [...Object.keys(pkg.dependencies), 'electron']) expect(html, name).toMatch(new RegExp(`>${name.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')}</(a|th)>`))
  })
})
