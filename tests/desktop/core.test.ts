import { describe, expect, it } from 'vitest'
import * as core from '../../electron/core.cjs'

const bytes = new Uint8Array([1, 2, 3])

describe('desktop file types', () => {
  it('opens the spreadsheet types and treats only .sheet as native', () => {
    for (const ext of ['sheet', 'xlsx', 'xlsm', 'csv', 'tsv', 'ods', 'parquet']) expect(core.fileTypeOf(`/a/b.${ext}`)?.ext).toBe(ext)
    expect(core.fileTypeOf('/a/B.XLSX')?.ext).toBe('xlsx')
    expect(core.fileTypeOf('/a/b.sheet')?.native).toBe(true)
    expect(core.fileTypeOf('/a/b.xlsx')?.native).toBe(false)
    expect(core.fileTypeOf('/a/b.exe')).toBeNull()
    expect(core.fileTypeOf('/a/noext')).toBeNull()
    expect(core.fileTypeOf('')).toBeNull()
  })

  it('takes files from a command line, skipping flags and other paths', () => {
    expect(core.filesFromArgv(['/App/Spreadsheet', '--dev', '.', 'data/x.csv', '/abs/y.sheet', 'z.txt'], '/home/me'))
      .toEqual(['/home/me/data/x.csv', '/abs/y.sheet'])
  })
})

describe('routing an opened file to a window', () => {
  const w = (id: number, path: string | null, pristine: boolean, focused = false) => ({ id, path, pristine, focused })
  it('focuses the window that already has the file', () => {
    expect(core.routeOpen('/x.sheet', [w(1, null, true, true), w(2, '/x.sheet', false)])).toEqual({ action: 'focus', id: 2 })
  })
  it('loads into the focused empty window', () => {
    expect(core.routeOpen('/x.sheet', [w(1, '/a.sheet', false), w(2, null, true, true)])).toEqual({ action: 'load', id: 2 })
  })
  it('uses the only window when it is empty, even unfocused (launch)', () => {
    expect(core.routeOpen('/x.sheet', [w(1, null, true)])).toEqual({ action: 'load', id: 1 })
  })
  it('opens a new window otherwise', () => {
    expect(core.routeOpen('/x.sheet', [w(1, null, false, true)])).toEqual({ action: 'new-window' })
    expect(core.routeOpen('/x.sheet', [])).toEqual({ action: 'new-window' })
  })
})

describe('IPC argument checks', () => {
  it('save-as needs a writable format and real bytes', () => {
    expect(core.validateSaveAsRequest({ defaultName: 'Budget.sheet', data: bytes })).toEqual({ defaultName: 'Budget.sheet', extension: 'sheet', data: bytes })
    expect(core.validateSaveAsRequest({ defaultName: '../../etc/passwd.sheet', data: bytes })?.defaultName).toBe('-..-etc-passwd.sheet')
    expect(core.validateSaveAsRequest({ defaultName: 'x.exe', data: bytes })).toBeNull()
    expect(core.validateSaveAsRequest({ defaultName: '.sheet', data: bytes })).toBeNull()
    expect(core.validateSaveAsRequest({ defaultName: 'x.sheet', data: [1, 2] })).toBeNull()
    expect(core.validateSaveAsRequest({ defaultName: 'x'.repeat(300) + '.sheet', data: bytes })).toBeNull()
    expect(core.validateSaveAsRequest(null)).toBeNull()
    expect(core.validateSaveAsRequest('x.sheet')).toBeNull()
  })

  it('save only writes to paths the window got from a dialog or the OS', () => {
    const known = new Set(['/Users/me/a.sheet'])
    expect(core.validateSaveRequest({ path: '/Users/me/a.sheet', data: bytes }, known)).toEqual({ path: '/Users/me/a.sheet', data: bytes })
    expect(core.validateSaveRequest({ path: '/Users/me/b.sheet', data: bytes }, known)).toBeNull()
    expect(core.validateSaveRequest({ path: '/Users/me/x/../a.sheet', data: bytes }, new Set(['/Users/me/x/../a.sheet']))).toBeNull()
    expect(core.validateSaveRequest({ path: 'a.sheet', data: bytes }, new Set(['a.sheet']))).toBeNull()
    expect(core.validateSaveRequest({ path: '/Users/me/a.sheet\0.txt', data: bytes }, known)).toBeNull()
    expect(core.validateSaveRequest({ path: '/Users/me/a.sheet', data: 'text' }, known)).toBeNull()
    // Imported files are known (opened) but never written back to.
    const opened = new Set(['/Users/me/book.xlsx', '/Users/me/macros.xlsm', '/Users/me/data.csv', '/Users/me/calc.ods', '/Users/me/BOOK.SHEET'])
    for (const file of ['/Users/me/book.xlsx', '/Users/me/macros.xlsm', '/Users/me/data.csv', '/Users/me/calc.ods']) expect(core.validateSaveRequest({ path: file, data: bytes }, opened), file).toBeNull()
    expect(core.validateSaveRequest({ path: '/Users/me/BOOK.SHEET', data: bytes }, opened)).not.toBeNull()
  })

  it('read (revert) needs a known path of an openable type', () => {
    expect(core.validateReadRequest({ path: '/a.sheet' }, new Set(['/a.sheet']))).toEqual({ path: '/a.sheet' })
    expect(core.validateReadRequest({ path: '/etc/hosts' }, new Set(['/etc/hosts']))).toBeNull()
    expect(core.validateReadRequest({ path: '/b.sheet' }, new Set(['/a.sheet']))).toBeNull()
  })

  it('document state cleans the title and ignores unknown paths', () => {
    const known = new Set(['/a.sheet'])
    expect(core.validateDocumentState({ title: 'Bud‮get\n', dirty: true, path: '/a.sheet' }, known)).toEqual({ title: 'Budget', dirty: true, path: '/a.sheet' })
    expect(core.validateDocumentState({ title: 'x', dirty: false, path: '/other.sheet' }, known)?.path).toBeNull()
    expect(core.validateDocumentState({ title: '', dirty: false }, known)?.title).toBe('Untitled')
    expect(core.validateDocumentState({ title: 'x', dirty: 'yes' }, known)).toBeNull()
    expect(core.validateDocumentState({ title: 5, dirty: false }, known)).toBeNull()
  })

  it('menu commands keep only well-formed palette entries', () => {
    const list = core.validateMenuCommands([
      { id: 'cmd:sheet.command.set-range-bold:3', title: 'Bold', detail: 'Home › Font', shortcut: '⌘+B' },
      { id: 'cmd:sheet.command.set-range-bold:3', title: 'Duplicate', detail: '' },
      { id: 'evil', title: 'x' },
      { id: 'app:Save', title: '' },
      'nope',
      { id: 'app:Keyboard Shortcuts', title: 'Keyboard Shortcuts', detail: 'Help', shortcut: null },
    ])
    expect(list).toEqual([
      { id: 'cmd:sheet.command.set-range-bold:3', title: 'Bold', detail: 'Home › Font', shortcut: '⌘+B' },
      { id: 'app:Keyboard Shortcuts', title: 'Keyboard Shortcuts', detail: 'Help', shortcut: null },
    ])
    expect(core.validateMenuCommands({})).toBeNull()
    expect(core.validateMenuCommands(new Array(6000).fill({}))).toBeNull()
  })

  it('external links are http(s) only, without credentials', () => {
    expect(core.safeExternalUrl('https://example.com/a?b=1')).toBe('https://example.com/a?b=1')
    expect(core.safeExternalUrl('http://example.com')).toBe('http://example.com/')
    for (const url of ['file:///etc/passwd', 'javascript:alert(1)', 'smb://host/share', 'https://user:pw@example.com', 'not a url', 42]) {
      expect(core.safeExternalUrl(url)).toBeNull()
    }
  })

  it('recognises the app origin exactly', () => {
    expect(core.isAppUrl('http://127.0.0.1:5000/index.html', 'http://127.0.0.1:5000')).toBe(true)
    expect(core.isAppUrl('http://127.0.0.1:5001/', 'http://127.0.0.1:5000')).toBe(false)
    expect(core.isAppUrl('http://127.0.0.1:5000.evil.com/', 'http://127.0.0.1:5000')).toBe(false)
    expect(core.isAppUrl('', 'http://127.0.0.1:5000')).toBe(false)
  })
})

describe('recent files', () => {
  it('keeps newest first without duplicates, capped', () => {
    let list: string[] = []
    for (let i = 0; i < 20; i++) list = core.addRecent(list, `/f${i}.sheet`)
    list = core.addRecent(list, '/f15.sheet')
    expect(list[0]).toBe('/f15.sheet')
    expect(list.length).toBe(core.MAX_RECENT)
    expect(new Set(list).size).toBe(list.length)
  })
  it('drops odd stored entries', () => {
    expect(core.parseRecent({ files: ['/a.sheet', 'rel.sheet', '/b.exe', 3, '/a.sheet', '/c.csv'] })).toEqual(['/a.sheet', '/c.csv'])
    expect(core.parseRecent(null)).toEqual([])
  })
})

describe('menu accelerators and menu model', () => {
  it('converts palette shortcut text', () => {
    expect(core.acceleratorFor('⌘+B')).toBe('CmdOrCtrl+B')
    expect(core.acceleratorFor('⌘+⇧+Z')).toBe('CmdOrCtrl+Shift+Z')
    expect(core.acceleratorFor('Ctrl+Shift+S')).toBe('CmdOrCtrl+Shift+S')
    expect(core.acceleratorFor('⌥+=')).toBe('Alt+=')
    expect(core.acceleratorFor('⌃+↓')).toBe('Ctrl+Down')
    expect(core.acceleratorFor('F4')).toBe('F4')
    expect(core.acceleratorFor('Del')).toBe('Delete')
    expect(core.acceleratorFor('⌘+<->')).toBeNull()
    expect(core.acceleratorFor(null)).toBeNull()
  })

  it('places ribbon tabs and app items in the menu bar', () => {
    const menus = core.buildCommandMenus([
      { id: 'cmd:bold:1', title: 'Bold', detail: 'Home › Font', shortcut: '⌘+B' },
      { id: 'cmd:chart:2', title: 'Column chart', detail: 'Insert › Charts', shortcut: null },
      { id: 'cmd:fn:3', title: 'AutoSum', detail: 'Formulas › Library', shortcut: null },
      { id: 'cmd:sort:4', title: 'Sort', detail: 'Data › Sort & Filter', shortcut: null },
      { id: 'cmd:ai:5', title: 'Ask Claude', detail: 'AI › Assistant', shortcut: null },
      { id: 'cmd:keys:6', title: 'Shortcuts', detail: 'Help › Help', shortcut: null },
      { id: 'app:Export as Excel workbook (.xlsx)', title: 'Export as Excel workbook (.xlsx)', detail: 'File', shortcut: null },
      { id: 'app:Appearance: Dark', title: 'Appearance: Dark', detail: 'View', shortcut: null },
    ])
    expect(menus.format).toEqual([{ label: 'Font', submenu: [{ label: 'Bold', id: 'cmd:bold:1', accelerator: 'CmdOrCtrl+B' }] }])
    expect(menus.insert.map((n) => n.label)).toEqual(['Charts', 'Formulas'])
    expect(menus.insert[1].submenu?.[0].label).toBe('Library')
    expect(menus.data.map((n) => n.label)).toEqual(['Sort & Filter', 'AI'])
    expect(menus.help).toEqual([{ label: 'Shortcuts', id: 'cmd:keys:6', accelerator: null }])
    expect(menus.file[0].id).toBe('app:Export as Excel workbook (.xlsx)')
    expect(menus.view[0].label).toBe('Appearance: Dark')
  })
})

describe('local server environment and policy', () => {
  it('reads only the server variables from the config file', () => {
    expect(core.parseServerEnv('ANTHROPIC_API_KEY="k"\nexport MARKET_PROVIDER=fake\nPATH=/x\nAI_ALLOWED_HOSTS=evil\n# c')).toEqual({ ANTHROPIC_API_KEY: 'k', MARKET_PROVIDER: 'fake' })
    // The keyless exchange-rate provider's switch, and nothing else starting with FX_.
    expect(core.parseServerEnv('FX_PROVIDER=frankfurter\nFX_OTHER=x\nMARKET_API_KEY=abc')).toEqual({ FX_PROVIDER: 'frankfurter', MARKET_API_KEY: 'abc' })
    // The SEC EDGAR import's contact line (server/edgar), and nothing else starting with SEC_.
    expect(core.parseServerEnv('SEC_USER_AGENT="Me/1.0 me@mail.test"\nSEC_OTHER=x')).toEqual({ SEC_USER_AGENT: 'Me/1.0 me@mail.test' })
  })
  it('pins the bind address and port; the shell environment wins', () => {
    const env = core.serverEnvironment({ HOST: '0.0.0.0', AI_ALLOWED_HOSTS: 'x', MARKET_PROVIDER: 'shell', PATH: '/bin' }, { MARKET_PROVIDER: 'file', ANTHROPIC_API_KEY: 'k' }, { port: 5555, dataDir: '/d' })
    expect(env.HOST).toBe('127.0.0.1')
    expect(env.PORT).toBe('5555')
    expect(env.AI_ALLOWED_HOSTS).toBeUndefined()
    expect(env.MARKET_PROVIDER).toBe('shell')
    expect(env.ANTHROPIC_API_KEY).toBe('k')
    expect(env.COLLAB_DATA_DIR).toBe('/d')
  })
  it('CSP allows only the app and its local server', () => {
    const csp = core.contentSecurityPolicy('http://127.0.0.1:5555')
    expect(csp).toContain("connect-src 'self' http://127.0.0.1:5555 ws://127.0.0.1:5555")
    expect(csp).toContain("object-src 'none'")
    expect(csp).not.toMatch(/https:|\*/)
    expect(csp).not.toContain('unsafe-inline\' \'wasm')
    // --dev keeps a policy too: only React Refresh's inline script is added.
    const dev = core.contentSecurityPolicy('http://localhost:5173', { dev: true })
    expect(dev).toContain("script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'")
    expect(dev).toContain("connect-src 'self' http://localhost:5173 ws://localhost:5173")
    expect(dev).toContain("img-src 'self' data: blob:")
  })
})

describe('menu model details', () => {
  it('lists a command once per place and nests tabs that share a menu', () => {
    const menus = core.buildCommandMenus([
      { id: 'app:Keyboard Shortcuts', title: 'Keyboard Shortcuts', detail: 'Help', shortcut: null },
      { id: 'cmd:workbook.shortcuts:1', title: 'Keyboard Shortcuts', detail: 'Help › Help', shortcut: null },
      { id: 'cmd:margins:2', title: 'Normal', detail: 'Page Layout › Margins', shortcut: null },
    ])
    expect(menus.help.length).toBe(1)
    expect(menus.format[0].label).toBe('Page Layout')
    expect(menus.format[0].submenu?.[0].label).toBe('Margins')
  })
})

describe('diagnostics: main-process errors', () => {
  it('saves problem reports as .zip', () => {
    expect(core.validateSaveAsRequest({ defaultName: 'spreadsheet-report-2026-12-13-0930.zip', data: bytes })?.extension).toBe('zip')
  })
  it('sends message and stack only, trimmed, with the home folder as ~', () => {
    const error = new TypeError('cannot read /Users/alice/x.json')
    error.stack = 'TypeError: cannot read /Users/alice/x.json\n    at f (/Users/alice/app/electron/main.cjs:1:2)'
    expect(core.mainErrorEntry(error, 'uncaughtException', '/Users/alice')).toEqual({
      message: 'uncaughtException: TypeError: cannot read ~/x.json',
      stack: 'TypeError: cannot read ~/x.json\n    at f (~/app/electron/main.cjs:1:2)',
    })
    expect(core.mainErrorEntry('window process gone (crashed, exit code 5)', 'render-process-gone')).toEqual({ message: 'render-process-gone: window process gone (crashed, exit code 5)' })
    // Objects are never stringified.
    expect(core.mainErrorEntry({ secret: 'x' }, '')).toEqual({ message: '[object]' })
    expect(core.mainErrorEntry('x'.repeat(5000), 'o').message).toHaveLength(2000)
  })
})

describe('File › Rename…', () => {
  const owned = new Set(['/Users/me/Reports/Q1.sheet', '/Users/me/Reports/data.xlsx'])
  it('renames a workbook this window owns, inside its own folder, adding .sheet', () => {
    expect(core.validateRenameRequest({ path: '/Users/me/Reports/Q1.sheet', name: 'Q1 final' }, owned)).toEqual({ from: '/Users/me/Reports/Q1.sheet', to: '/Users/me/Reports/Q1 final.sheet' })
    expect(core.validateRenameRequest({ path: '/Users/me/Reports/Q1.sheet', name: 'q1.SHEET' }, owned)).toEqual({ from: '/Users/me/Reports/Q1.sheet', to: '/Users/me/Reports/q1.SHEET' })
  })
  it('refuses other files, other folders, hidden and odd names, and no change', () => {
    const rename = (path: string, name: unknown) => core.validateRenameRequest({ path, name }, owned)
    expect(rename('/Users/me/Reports/other.sheet', 'x')).toBeNull() // not this window's
    expect(rename('/Users/me/Reports/data.xlsx', 'x')).toBeNull() // not a Spreads workbook
    for (const name of ['../escape', 'a/b', 'a\\b', 'a:b', '.hidden', '.sheet', '  ', '', 'a\u202egnp.sheet', 'tab\there', 'x'.repeat(200), 42, null]) {
      expect(rename('/Users/me/Reports/Q1.sheet', name)).toBeNull()
    }
    expect(rename('/Users/me/Reports/Q1.sheet', 'Q1')).toBeNull() // same name
    expect(core.validateRenameRequest('nope', owned)).toBeNull()
  })
})
