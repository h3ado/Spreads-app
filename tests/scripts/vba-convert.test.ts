import type { Injector } from '@univerjs/presets'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import vm from 'node:vm'
import { afterEach, describe, expect, it } from 'vitest'
import { ScriptRunner } from '../../src/scripts/runner'
import { readCfb } from '../../src/scripts/vba/cfb'
import { convertModule, convertProject, findDangers } from '../../src/scripts/vba/convert'
import { compress, decompress } from '../../src/scripts/vba/ovba'
import { MAX_MODULE_BYTES, MAX_PROJECT_BYTES, readVbaProject, visibleSource } from '../../src/scripts/vba/project'
import { MACRO_MODULE } from '../fixtures/models/models'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker } from './helpers'

/** The converted body of `Sub Test1()` around a snippet, indentation of the function removed. */
function body(snippet: string): string[] {
  const r = convertModule({ name: 'M', source: `Sub Test1()\n${snippet}\nEnd Sub` })
  const lines = r.source.split('\n')
  const start = lines.indexOf('async function Test1() {')
  const end = lines.indexOf('}', start)
  return lines.slice(start + 1, end).map((l) => l.slice(2))
}

/** Compiles (never runs) the draft, as the sandbox would: it must be valid JavaScript. */
function compiles(source: string): boolean {
  new vm.Script(`(async () => {\n${source}\n})`)
  return true
}

const SHEET = 'workbook.getActiveWorksheet()'

describe('VBA to script translation: statements and objects', () => {
  const cases: Array<[string, string, string[]]> = [
    ['Dim with types, ":" separators, "" in strings', 'Dim n As Integer, s As String, ok As Boolean\nn = 5: s = "a""b": ok = True', ['let n = 0', "let s = ''", 'let ok = false', 'n = 5', 's = "a\\"b"', 'ok = true']],
    ['Range().Value read and write', 'Range("A1").Value = 10\nRange("B1").Value = Range("A1").Value * 2', [`await ${SHEET}.getRange("A1").setValue(10)`, `await ${SHEET}.getRange("B1").setValue((await ${SHEET}.getRange("A1").getValue()) * 2)`]],
    ['the default property .Value', 'Dim x\nRange("A1") = "x"\nx = Range("A1")', ['let x = undefined', `await ${SHEET}.getRange("A1").setValue("x")`, `x = (await ${SHEET}.getRange("A1").getValue())`]],
    ['Cells(r, c), 1-based, and a column letter', 'Dim r As Long\nCells(2, 3).Value = "hi"\nCells(r + 1, "B").Value = 1', ['let r = 0', `await ${SHEET}.getCell(1, 2).setValue("hi")`, `await ${SHEET}.getCell((r + 1) - 1, 1).setValue(1)`]],
    ['.Formula read and write', 'Dim f As String\nRange("C1").Formula = "=SUM(A1:A3)"\nf = Range("C1").Formula', ["let f = ''", `await ${SHEET}.getRange("C1").setFormula("=SUM(A1:A3)")`, `f = (await ${SHEET}.getRange("C1").getFormula())`]],
    ['.Offset and .Resize, .ClearContents', 'Range("A1").Offset(1, 2).Value = 3\nRange("A1").Resize(2, 3).ClearContents', [`await ${SHEET}.getRange("A1").getOffsetRange(1, 2).setValue(3)`, `await (await vbaResize(${SHEET}.getRange("A1"), 2, 3)).clear('contents')`]],
    ['Worksheets("X"), Sheets("X").Activate, ActiveSheet', 'Worksheets("Data").Range("A1").Value = 1\nSheets("Other").Activate\nActiveSheet.Range("B2").Select', ['await workbook.getWorksheet("Data").getRange("A1").setValue(1)', 'await workbook.getWorksheet("Other").activate()', `await ${SHEET}.getRange("B2").select()`]],
    ['Set a worksheet variable, Worksheets(n), .Name =', 'Dim ws As Worksheet\nSet ws = Worksheets(2)\nws.Name = "Renamed"', ['let ws = null', 'ws = (await workbook.getWorksheets())[1]', 'await ws.setName("Renamed")']],
    ['.Interior.Color with RGB and a colour constant, .Font.Bold', 'Range("A1:B2").Interior.Color = RGB(255, 0, 0)\nRange("A1").Interior.Color = vbYellow\nRange("A1").Font.Bold = True', [`await ${SHEET}.getRange("A1:B2").setFormat({ fill: "#FF0000" })`, `await ${SHEET}.getRange("A1").setFormat({ fill: "#FFFF00" })`, `await ${SHEET}.getRange("A1").setFormat({ bold: true })`]],
    ['If / ElseIf / Else', 'Dim x As Long, y As Long\nIf x > 1 Then\n  y = 1\nElseIf x = 1 Then\n  y = 2\nElse\n  y = 3\nEnd If', ['let x = 0', 'let y = 0', 'if (x > 1) {', '  y = 1', '} else if (x == 1) {', '  y = 2', '} else {', '  y = 3', '}']],
    ['one-line If … Then … Else', 'Dim x As Boolean, y As Long\nIf x Then y = 1 Else y = 2', ['let x = false', 'let y = 0', 'if (x) {', '  y = 1', '} else {', '  y = 2', '}']],
    ['For … To … Step', 'Dim i As Long, total As Long\nFor i = 1 To 10 Step 2\n  total = total + i\nNext i', ['let i = 0', 'let total = 0', 'for (i = 1; i <= 10; i += 2) {', '  total = total + i', '}']],
    ['For with a negative Step', 'Dim i As Long\nFor i = 10 To 1 Step -1\n  Debug.Print i\nNext', ['let i = 0', 'for (i = 10; i >= 1; i += -1) {', '  console.log(i)', '}']],
    ['For Each over a Range', 'Dim c As Range\nFor Each c In Range("A1:A3")\n  c.Value = c.Value * 2\nNext c', ['let c = null', `const __range1 = ${SHEET}.getRange("A1:A3")`, 'const __rows1 = await __range1.getRowCount(), __columns1 = await __range1.getColumnCount()', 'for (let __i1 = 0; __i1 < __rows1 * __columns1; __i1++) {', '  c = __range1.getCell(Math.floor(__i1 / __columns1), __i1 % __columns1)', '  await c.setValue((await c.getValue()) * 2)', '}']],
    ['For Each over the worksheets', 'Dim ws As Worksheet\nFor Each ws In Worksheets\n  Debug.Print ws.Name\nNext', ['let ws = null', 'for (ws of await workbook.getWorksheets()) {', '  console.log((await ws.getName()))', '}']],
    ['Do While … Loop', 'Dim i As Long\nDo While i < 5\n  i = i + 1\nLoop', ['let i = 0', 'while (i < 5) {', '  i = i + 1', '}']],
    ['Do … Loop Until', 'Dim i As Long\nDo\n  i = i + 1\nLoop Until i >= 5', ['let i = 0', 'do {', '  i = i + 1', '} while (!(i >= 5))']],
    ['Select Case with Is, To, lists and Else', 'Dim score As Long, grade As String\nSelect Case score\n  Case Is >= 90\n    grade = "A"\n  Case 80 To 89\n    grade = "B"\n  Case 70, 75\n    grade = "C"\n  Case Else\n    grade = "F"\nEnd Select', ['let score = 0', "let grade = ''", 'const __select1 = score', 'if (__select1 >= 90) {', '  grade = "A"', '} else if (__select1 >= 80 && __select1 <= 89) {', '  grade = "B"', '} else if (__select1 == 70 || __select1 == 75) {', '  grade = "C"', '} else {', '  grade = "F"', '}']],
    ['MsgBox and & concatenation', 'Dim name As String\nMsgBox "Hello " & name & "!"', ["let name = ''", 'console.log("Hello " + String(name ?? \'\') + "!")']],
    ['string functions', 'Dim t As String, s As String\ns = UCase(Left(t, 3)) & Mid(t, 2, 2) & Trim(t) & Right(t, 2)', ["let t = ''", "let s = ''", "s = String(t ?? '').slice(0, 3).toUpperCase() + String(t ?? '').substr(1, 2) + String(t ?? '').trim() + vbaRight(t, 2)"]],
    ['Len, InStr, Replace, CStr and conversions', 'Dim t As String, n As Double\nn = Len(t) + InStr(t, "x") + CDbl("2") + Int(2.5)\nt = Replace(CStr(n), ".", ",")', ["let t = ''", 'let n = 0', "n = ((String(t ?? '').length + (String(t ?? '').indexOf(\"x\") + 1)) + Number(\"2\")) + Math.floor(2.5)", 't = String(n ?? \'\').split(".").join(",")']],
    ['numeric operators Mod, \\, ^ and logic', 'Dim n As Double, a As Boolean, b As Boolean, c As Boolean, d As Boolean\nn = 7 Mod 3 + 7 \\ 2 + 2 ^ 3\nb = Not (a And c) Or d', ['let n = 0', 'let a = false', 'let b = false', 'let c = false', 'let d = false', 'n = ((7 % 3) + Math.trunc(7 / 2)) + (2 ** 3)', 'b = (!(a && c)) || d']],
    ['comments, trailing comments, Rem', "Dim x As Long\n' a comment\nx = 1 ' trailing comment\nRem old style", ['let x = 0', '// a comment', 'x = 1 // trailing comment', '// old style']],
    ['With blocks', 'With Range("A1")\n  .Value = 5\n  .Font.Italic = True\nEnd With', [`const __with1 = ${SHEET}.getRange("A1")`, 'await __with1.setValue(5)', 'await __with1.setFormat({ italic: true })']],
    ['the last-row idiom Cells(Rows.Count, 1).End(xlUp).Row', 'Dim lastRow As Long\nlastRow = Cells(Rows.Count, 1).End(xlUp).Row', ['let lastRow = 0', `lastRow = ((await ${SHEET}.getCell((await vbaLastRow(${SHEET}, 0)) - 1, 0).getRowIndex()) + 1)`]],
    ['Application settings dropped, WorksheetFunction.Sum', 'Dim total As Double\nApplication.ScreenUpdating = False\ntotal = WorksheetFunction.Sum(Range("A1:A3"))', ['let total = 0', '// Not needed in a script (line 3): Application.ScreenUpdating = False', `total = vbaWorksheetFunction("sum", (await ${SHEET}.getRange("A1:A3").getValues()))`]],
  ]
  for (const [name, snippet, expected] of cases) {
    it(name, () => {
      expect(body(snippet)).toEqual(expected)
    })
  }

  it('Functions return values, Subs are called with await, Exit Sub returns', () => {
    const r = convertModule({ name: 'Calc', source: 'Function Twice(x As Double) As Double\n    Twice = x * 2\nEnd Function\n\nSub Run1()\n    Dim y As Double\n    y = Twice(4)\n    If y > 5 Then Exit Sub\n    Call Helper(y)\nEnd Sub\n\nPrivate Sub Helper(ByVal v As Double)\n    Range("A1").Value = v\nEnd Sub\n' })
    expect(r.procedures).toEqual(['Twice', 'Run1', 'Helper'])
    expect(r.entry).toBe('Run1')
    expect(r.source).toContain('async function main(workbook) {\n  await Run1()\n}')
    expect(r.source).toContain('async function Twice(x) {\n  let Twice_result\n  Twice_result = x * 2\n  return Twice_result\n}')
    expect(r.source).toContain('  y = (await Twice(4))\n  if (y > 5) {\n    return\n  }\n  await Helper(y)')
    expect(r.notConverted).toBe(0)
    expect(compiles(r.source)).toBe(true)
  })
})

describe('VBA to script translation: what is never converted', () => {
  it('unsupported and dangerous constructs become NOT CONVERTED comments with a warning, never an equivalent', () => {
    const lines = body('Shell "calc.exe"\nSet fso = CreateObject("Scripting.FileSystemObject")\nKill "C:\\x.txt"\np = Environ("USERPROFILE")\nSendKeys "{ENTER}"\nApplication.Run "Other"\nWorkbooks.Open "C:\\a.xlsx"\nOpen "C:\\a.txt" For Output As #1\nOn Error Resume Next')
    expect(lines.filter((l) => l.startsWith('// NOT CONVERTED'))).toHaveLength(9)
    expect(lines.every((l) => l.startsWith('// NOT CONVERTED') || /^let /.test(l))).toBe(true)
    const r = convertModule({ name: 'M', source: 'Sub A()\nShell "calc.exe"\nEnd Sub' })
    expect(r.warnings).toEqual([{ line: 2, kind: 'not-converted', message: 'Starting programs is not possible in scripts.', text: 'Shell "calc.exe"' }])
    expect(r.source).toContain('1 statement was not converted')
  })

  it('a block header that cannot be converted stops the script there when reached', () => {
    const r = convertModule({ name: 'M', source: 'Sub A()\nIf Dir("C:\\x") <> "" Then\n  Range("A1").Value = 1\nElse\n  Range("A1").Value = 2\nEnd If\nEnd Sub' })
    expect(r.source).toContain('if (notConverted(2)) {')
    expect(r.source).toContain('function notConverted(line) {')
    expect(compiles(r.source)).toBe(true)
  })

  it('Declare, Property and Type blocks at module level are not converted', () => {
    const r = convertModule({ name: 'M', source: 'Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long\nType Point\n  X As Long\nEnd Type\nSub A()\nEnd Sub' })
    expect(r.source).toContain('// NOT CONVERTED (line 1): Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long')
    expect(r.source).toContain('// NOT CONVERTED (line 2): Type Point')
    expect(r.warnings.map((w) => w.message)).toEqual(['System library calls are not possible in scripts.', 'User-defined types are not converted.'])
  })

  it('hostile source cannot inject code: line separators in comments, odd names, deep nesting', () => {
    const r = convertModule({ name: 'M', source: `Sub A()\n' harmless\u2028fetch("http://x")\nx = 1 ' end\u2029console.log(1)\nDim y As Long: y = ${'('.repeat(3000)}1${')'.repeat(3000)}\nfunction = 2\nEnd Sub\nSub B\u2028()\nEnd Sub` })
    expect(compiles(r.source)).toBe(true)
    for (const line of r.source.split(/\r?\n|\u2028|\u2029/)) {
      // Whatever the comments held stays behind "//" on its own line.
      expect(line.split('//')[0]).not.toMatch(/fetch\("http|console\.log\(1\)/)
    }
    expect(r.source).not.toMatch(/\u2028|\u2029/)
  })

  it('flags potentially dangerous lines in code, not in strings or comments, and auto-run macros', () => {
    const source = 'Sub Auto_Open()\n  Shell "cmd"\n  MsgBox "Shell is fine in a string" \' CreateObject in a comment\n  Set o = CreateObject("WScript.Shell")\n  Kill "x"\n  p = Environ$("TEMP")\n  URLDownloadToFile 0, "http://x", "c:\\y", 0, 0\nEnd Sub\nPrivate Declare Function X Lib "user32" () As Long'
    expect(findDangers('Module1', source).map((d) => [d.line, d.keyword])).toEqual([[1, 'Auto_Open'], [2, 'Shell'], [4, 'CreateObject'], [5, 'Kill'], [6, 'Environ'], [7, 'URLDownloadToFile'], [9, 'Declare']])
    const dangers = findDangers('Module1', source)
    expect(dangers.find((d) => d.keyword === 'Shell')?.reason).toBe('starts another program')
    expect(dangers.find((d) => d.keyword === 'Auto_Open')?.reason).toMatch(/runs by itself/)
    expect(convertModule({ name: 'Module1', source }).dangers).toHaveLength(dangers.length)
  })
})

describe('VBA project reading: MS-OVBA decompression and size caps', () => {
  it('reads the fixture vbaProject.bin (CFB + compressed modules) back to the module source', () => {
    const bin = new Uint8Array(readFileSync(join(__dirname, '..', 'fixtures', 'models', 'vbaProject.bin')))
    const project = readVbaProject(bin)
    expect(project.modules.map((m) => [m.name, m.kind])).toEqual([['ThisWorkbook', 'document'], ['Sheet1', 'document'], ['Module1', 'standard']])
    expect(visibleSource(project.modules[2].source).trimEnd()).toBe(MACRO_MODULE.trimEnd())
    // Only Module1 has code to convert.
    expect(convertProject(project.modules.map((m) => ({ name: m.name, source: visibleSource(m.source) }))).map((c) => c.module)).toEqual(['Module1'])
  })

  it('decompresses the spec example and stops past the output cap', () => {
    // [MS-OVBA] 3.2.3: 73 × "a" in 7 bytes.
    const packed = Uint8Array.from([0x01, 0x03, 0xb0, 0x02, 0x61, 0x45, 0x00])
    expect(decompress(packed).length).toBe(73)
    expect(() => decompress(packed, 0, 50)).toThrow(/larger than/)
    const big = compress(new Uint8Array(20_000).fill(0x41))
    expect(() => decompress(big, 0, 10_000)).toThrow(/larger than/)
    expect(decompress(big).length).toBeGreaterThanOrEqual(20_000)
  })

  it('treats bytes as untrusted: bad signatures, truncation and out-of-range offsets fail cleanly', () => {
    expect(() => decompress(Uint8Array.of(0x01, 0x03), 5)).toThrow(/compressed container/)
    expect(() => decompress(Uint8Array.of(0x01, 0x05, 0xb0, 0x01, 0xff))).toThrow(/truncated/)
    // A copy token pointing before the chunk start.
    expect(() => decompress(Uint8Array.of(0x01, 0x02, 0xb0, 0x01, 0xff, 0xff))).toThrow(/before chunk start/)
    expect(() => readCfb(new Uint8Array(100))).toThrow(/compound file/)
    const header = new Uint8Array(1024)
    header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
    header[30] = 20 // sector size 2^20: not allowed
    expect(() => readCfb(header)).toThrow(/sector size/)
    expect(() => readVbaProject(new Uint8Array(MAX_PROJECT_BYTES + 1))).toThrow(/larger than 16 MB/)
    expect(MAX_MODULE_BYTES).toBe(2 * 1024 * 1024)
  })
})

describe('a converted draft runs through the normal script runner', () => {
  let engine: HeadlessEngine | null = null
  afterEach(() => {
    engine?.dispose()
    engine = null
  })

  it('FillSquares from the fixture fills the sheet; Cleanup is not converted', async () => {
    engine = createHeadlessEngine({ workbook: { id: 'wb', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20 } } } })
    const api = engine.univerAPI
    const injector = (api as unknown as { _injector: Injector })._injector
    const draft = convertModule({ name: 'Module1', source: MACRO_MODULE })
    expect(draft.entry).toBe('FillSquares')
    expect(draft.source).toContain('// NOT CONVERTED (line 19): Shell "cmd /c del *.*"')
    expect(draft.dangers.map((d) => d.keyword)).toEqual(['Shell', 'Kill'])
    const runner = new ScriptRunner(api, () => vmWorker(), injector)
    const output: string[] = []
    const outcome = await runner.run({ unitId: 'wb', name: draft.scriptName, source: draft.source, onConsole: (level, text) => output.push(`${level}: ${text}`) }).done
    expect(outcome.ok).toBe(true)
    await api.getFormula().onCalculationResultApplied()
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    expect(sheet.getRange('A1:B5').getValues()).toEqual([[1, 1], [2, 4], [3, 9], [4, 16], [5, 25]])
    expect(sheet.getRange('B3').getFormula()).toBe('=A3^2')
    expect(sheet.getRange('C1:D1').getValues()).toEqual([['Total', 55]])
    expect(sheet.getRange('C2').getValue()).toBe('DONE')
    expect(output).toEqual(['log: Filled 5 rows'])
  })
})
