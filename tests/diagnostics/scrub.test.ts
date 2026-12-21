import { describe, expect, it } from 'vitest'
import { scrub, scrubStack } from '../../src/diagnostics/scrub'

const s = (text: string) => scrub(text, { appOrigin: 'http://localhost:5173' })

describe('scrub: paths', () => {
  it('macOS and Linux home folders', () => {
    expect(s("ENOENT: no such file, open '/Users/alice/Documents/Budget 2025.xlsx'")).toBe("ENOENT: no such file, open '<path>'")
    expect(s('cannot read /home/bob/secret/plan.csv')).toBe('cannot read <path>')
    expect(s('/Users/alice/Library/Application Support/Spreadsheet/recent.json')).toBe('<path>')
    expect(s('saved to ~/Desktop/q3.sheet')).toBe('saved to <path>')
    expect(s('tmp file /private/var/folders/xy/T/abc.tmp gone')).not.toMatch(/folders|abc/)
    expect(s('/Volumes/USB/Clients/acme.xlsx')).toBe('<path>')
  })
  it('keeps only the app part of a path into the app', () => {
    expect(s('at createWindow (/Users/alice/Apps/Spreadsheet/electron/main.cjs:130:5)')).toBe('at createWindow (<app>/electron/main.cjs:130:5)')
    expect(s('/Users/alice/x/node_modules/jszip/lib/index.js')).toBe('<app>/node_modules/jszip/lib/index.js')
  })
  it('Windows paths, with spaces, and network shares', () => {
    expect(s('Could not open C:\\Users\\Alice Smith\\Documents\\Payroll.xlsx')).toBe('Could not open <path>')
    expect(s("open 'D:\\Finance\\2025\\q1.xlsx' failed")).toBe("open '<path>' failed")
    expect(s('\\\\fileserver\\share\\hr\\salaries.xlsx is locked')).not.toMatch(/fileserver|salaries/)
    expect(s('C:/Users/alice/report.csv')).not.toMatch(/alice/)
  })
  it('file: URLs', () => {
    expect(s('Failed to load file:///Users/alice/Desktop/data.csv')).toBe('Failed to load <path>')
    expect(s('file:///C:/Users/Bob/plan.xlsx')).not.toMatch(/Bob|plan/)
  })
})

describe('scrub: addresses, URLs and secrets', () => {
  it('server key variables and Settings › API keys fields', () => {
    const out = scrub('MARKET_API_KEY=fakemarket0000 CONN_SALES_TOKEN=conn0000 {"marketKey":"fakemarket0000","anthropicKey":"sk-ant-test-0000"}')
    expect(out).not.toContain('fakemarket0000')
    expect(out).not.toContain('conn0000')
    expect(out).not.toContain('sk-ant-test-0000')
    expect(out).toContain('MARKET_API_KEY=<secret>')
  })

  it('e-mail addresses', () => {
    expect(s('User alice.smith+work@example.co.uk is not allowed')).toBe('User <email> is not allowed')
  })
  it('URLs on other sites are removed whole', () => {
    expect(s('fetch https://api.example.com/v1/customers/123?key=abc failed')).toBe('fetch <url> failed')
    expect(s('GET http://10.0.0.5:8080/internal/report')).toBe('GET <url>')
  })
  it("the app's own URLs keep their path but lose query and fragment", () => {
    expect(s('at x (http://localhost:5173/src/app/App.tsx?t=1712345678901:10:5)')).toBe('at x (http://localhost:5173/src/app/App.tsx?<query>:10:5)')
    expect(s('http://localhost:5173/#share=abcdefabcdefabcdefabcdefabcdefabcdef')).toBe('http://localhost:5173/#<fragment>')
    expect(s('http://127.0.0.1:4173/assets/index-B3x9f.js:1:234567')).toBe('http://127.0.0.1:4173/assets/index-B3x9f.js:1:234567')
  })
  it('query tokens never survive, wherever they are', () => {
    expect(s('http://localhost:5173/api/x?key=SECRETKEY123&user=al')).not.toMatch(/SECRETKEY|user=al/)
    expect(s('request ?key=hunter2&sig=zzz')).not.toMatch(/hunter2|zzz/)
    expect(s('api_key=sk-live-1234567890abcdef')).not.toMatch(/1234567890/)
    expect(s('password: hunter2 rejected')).toBe('password: <secret> rejected')
  })
  it('Bearer tokens and well-known key shapes', () => {
    expect(s('Authorization: Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxIn0.sig')).not.toMatch(/eyJ/)
    expect(s('header was Bearer abc.def-ghi')).toBe('header was Bearer <token>')
    expect(s('using sk-ant-api03-AAAAAAAAAAAAAAAAAAAA')).toBe('using <secret>')
    expect(s('token ghp_abcdefghijklmnop1234')).not.toMatch(/ghp_/)
  })
  it('long opaque tokens', () => {
    expect(s('share token 9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08 expired')).toBe('share token <token> expired')
  })
})

describe('scrub: numbers, quoted text, formulas', () => {
  it('long digit runs, grouped or not', () => {
    expect(s('card 4111 1111 1111 1111 declined')).toBe('card <number> declined')
    expect(s('account 12345678 not found')).toBe('account <number> not found')
    expect(s('call +44 20-7946-0958')).not.toMatch(/7946/)
    // Short numbers and line:column stay.
    expect(s('row 42 of 1000')).toBe('row 42 of 1000')
    expect(s('index.js:1:1234567')).toBe('index.js:1:1234567')
  })
  it('quoted text that is not a code name', () => {
    expect(s("Cannot convert 'Revenue 2025' to a number")).toBe("Cannot convert '<text>' to a number")
    expect(s('Unexpected token "Acme Corp" in JSON')).toBe('Unexpected token "<text>" in JSON')
    expect(s('No sheet called “Salaries”')).toBe('No sheet called “<text>”')
    expect(s("value 'ACME' is not valid")).toBe("value '<text>' is not valid")
    expect(s('lookup ?user=alice&id=5 failed')).toBe('lookup ?<query> failed')
    expect(s('No sheet called “Q3 salaries”')).toBe('No sheet called “<text>”')
    // Property names stay: they say which code failed.
    expect(s("Cannot read properties of undefined (reading 'getSheetId')")).toBe("Cannot read properties of undefined (reading 'getSheetId')")
    expect(s("Cannot read properties of null (reading 'length')")).toBe("Cannot read properties of null (reading 'length')")
    expect(s('command "sheet.command.set-range-values" failed')).toBe('command "sheet.command.set-range-values" failed')
    expect(s("can't do that, don't")).toBe("can't do that, don't")
  })
  it('formulas and sheet references', () => {
    expect(s('could not evaluate =VLOOKUP(A2,Prices!A:B,2,FALSE) here')).toBe('could not evaluate <formula> here')
    expect(s('bad ref Salaries!B12')).toBe('bad ref <sheet>!B12')
    expect(s("bad ref 'Q3 plan'!$A$1:$B$4")).toBe('bad ref <sheet>!$A$1:$B$4')
    expect(s('formula: =A2.Price')).toBe('formula: <formula>')
  })
})

describe('scrub: robustness', () => {
  it('never throws and cuts long text', () => {
    expect(scrub(undefined)).toBe('')
    expect(scrub({ toString() { throw new Error('x') } })).toBe('<unreadable>')
    expect(scrub('ab '.repeat(2000), { max: 100 })).toHaveLength(100)
  })
  it('stacks: scrubbed and trimmed to whole lines', () => {
    const stack = ['Error: boom /Users/alice/x.csv', ...Array.from({ length: 400 }, (_, i) => `    at fn${i} (http://localhost:5173/src/mod${i}.ts?v=1:${i}:2)`)].join('\n')
    const out = scrubStack(stack, { appOrigin: 'http://localhost:5173' })!
    expect(out.length).toBeLessThanOrEqual(4096 + 40)
    expect(out).toMatch(/more lines$/)
    expect(out).not.toMatch(/alice|v=1/)
    expect(out.split('\n')[1]).toBe('    at fn0 (http://localhost:5173/src/mod0.ts?<query>:0:2)')
    expect(scrubStack(undefined)).toBeUndefined()
  })
})
