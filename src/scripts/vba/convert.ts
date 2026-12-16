/**
 * Developer › Macros › Convert VBA Macros: a translator from a useful subset of VBA to the app's
 * script language (JavaScript against the workbook API in src/scripts/api-types.ts).
 *
 * The output is a DRAFT the user reviews and runs themselves through the normal script runner
 * (sandbox worker, one undo step). Nothing here runs anything. VBA source is untrusted: the
 * translator tokenises and parses it and writes only code it generated itself (identifiers checked
 * and renamed away from JavaScript words, strings re-quoted, numbers re-printed, comments on one
 * line with line separators removed). Statements it cannot translate become a
 * `// NOT CONVERTED (line n): …` comment and a warning, never an equivalent; block headers it cannot
 * translate call `notConverted(n)`, which stops the script with an error when reached.
 *
 * Supported: Sub/Function (arguments, return values, Exit), Dim/Static/Const/ReDim, Set/Let,
 * If/ElseIf/Else (block and one-line), For/Next (Step), For Each over a Range or the worksheets,
 * Do While/Until … Loop, Do … Loop While/Until, While/Wend, Select Case (lists, To, Is), With;
 * Range("A1"), Cells(r, c), .Value/.Value2/.Formula/.Text, .Offset, .Resize, .Cells, .Row, .Column,
 * .Rows.Count, .Columns.Count, .Count, .Address, .EntireRow/.EntireColumn, .End(xlUp) on
 * Cells(Rows.Count, c), Worksheets("X")/Sheets("X")/Worksheets(n)/ActiveSheet/ActiveCell/Selection,
 * .ClearContents/.Clear/.ClearFormats/.Select/.Activate/.Merge/.UnMerge/.AutoFilter, .Interior.Color,
 * .Font.Bold/.Italic/.Underline/.Color/.Size/.Name, .NumberFormat, .HorizontalAlignment, sheet .Name;
 * MsgBox and Debug.Print (to the Output pane), string, conversion and maths functions, RGB, colour
 * constants, WorksheetFunction.Sum/Max/Min/Average/Count, operators (& + - * / \ ^ Mod, comparisons,
 * And/Or/Not/Xor), comments.
 *
 * Pure: no Univer, no DOM.
 */

export interface ConvertWarning {
  /** 1-based line in the module source. */
  line: number
  kind: 'not-converted' | 'note'
  message: string
  /** The source line (trimmed). */
  text: string
}

export interface DangerFlag {
  module: string
  line: number
  /** The VBA word that was found (Shell, CreateObject, …). */
  keyword: string
  reason: string
  text: string
}

export interface ConvertedModule {
  module: string
  /** Proposed script name (letters, digits, _). */
  scriptName: string
  /** The JavaScript draft. */
  source: string
  warnings: ConvertWarning[]
  dangers: DangerFlag[]
  /** Subs and Functions found, in order. */
  procedures: string[]
  /** The Sub `main` calls, or null when there is none without arguments. */
  entry: string | null
  /** Statements translated and statements left as NOT CONVERTED comments. */
  converted: number
  notConverted: number
}

// ------------------------------------------------------------------ dangerous calls

const DANGERS: Record<string, string> = {
  shell: 'starts another program',
  createobject: 'creates a COM object (file system, network, other applications)',
  getobject: 'connects to a COM object or file',
  declare: 'declares a call into a Windows or Mac system library',
  urldownloadtofile: 'downloads a file from the internet',
  environ: 'reads environment variables (user name, paths)',
  kill: 'deletes files',
  sendkeys: 'types keystrokes into whatever window is active',
  callbyname: 'calls a member chosen at run time',
  executeexcel4macro: 'runs an Excel 4 macro',
  macscript: 'runs AppleScript',
  appletscripttask: 'runs AppleScript',
  applescripttask: 'runs AppleScript',
  shellexecute: 'starts another program',
  vbproject: 'reads or changes VBA code itself',
}

/** Names Excel runs by itself (opening the workbook, events). */
const AUTO_RUN = /^(auto_open|auto_close|workbook_open|workbook_beforeclose|workbook_activate|document_open|autoopen|autoexec)$/i

/**
 * Lines that use calls which are potentially dangerous in Excel (we never run them). Code only:
 * words inside strings and comments are not flagged.
 */
export function findDangers(module: string, source: string): DangerFlag[] {
  const out: DangerFlag[] = []
  const lines = source.replace(/\r\n?/g, '\n').split('\n')
  lines.forEach((raw, i) => {
    const text = raw.trim()
    if (/^attribute\s/i.test(text)) return
    const code = stripComment(text)
    const tokens = tokenize(code)
    const words = tokens ? tokens.filter((t) => t.t === 'id').map((t) => t.v.toLowerCase()) : (code.match(/[A-Za-z_][A-Za-z0-9_]*/g) ?? []).map((w) => w.toLowerCase())
    const seen = new Set<string>()
    for (const word of words) {
      const reason = DANGERS[word]
      if (reason && !seen.has(word)) {
        seen.add(word)
        out.push({ module, line: i + 1, keyword: tokens?.find((t) => t.t === 'id' && t.v.toLowerCase() === word)?.v ?? word, reason, text: oneLine(text) })
      }
    }
    const proc = /^(?:(?:public|private|friend)\s+)?(?:static\s+)?sub\s+([A-Za-z][A-Za-z0-9_]*)/i.exec(code)
    if (proc && AUTO_RUN.test(proc[1])) out.push({ module, line: i + 1, keyword: proc[1], reason: 'runs by itself in Excel when the workbook opens, closes or is activated', text: oneLine(text) })
  })
  return out
}

// ------------------------------------------------------------------ tokens

type Tok = { t: 'id' | 'num' | 'str' | 'op' | 'date'; v: string; n?: number }

const oneLine = (text: string) => text.replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, ' ').slice(0, 300)

/** The code of a line without its comment ('… or Rem …), strings kept. */
function stripComment(line: string): string {
  let inString = false
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]
    if (ch === '"') inString = !inString
    else if (!inString && ch === "'") return line.slice(0, i)
    else if (!inString && /^rem(\s|$)/i.test(line.slice(i)) && (i === 0 || /[\s:]/.test(line[i - 1])) && /^\s*$/.test(line.slice(0, i).replace(/.*:/, ''))) return line.slice(0, i)
  }
  return line
}

/** The comment of a line, or null. */
function commentOf(line: string): string | null {
  const code = stripComment(line)
  if (code.length === line.length) return null
  return line.slice(code.length).replace(/^'|^rem/i, '').trim()
}

function tokenize(text: string): Tok[] | null {
  const out: Tok[] = []
  let i = 0
  while (i < text.length) {
    const ch = text[i]
    if (ch === ' ' || ch === '\t') {
      i++
      continue
    }
    let m: RegExpExecArray | null
    const rest = text.slice(i)
    if (ch === '"') {
      let s = ''
      let j = i + 1
      for (;;) {
        if (j >= text.length) return null
        if (text[j] === '"') {
          if (text[j + 1] === '"') {
            s += '"'
            j += 2
            continue
          }
          break
        }
        s += text[j++]
      }
      out.push({ t: 'str', v: s })
      i = j + 1
    } else if ((m = /^&H([0-9A-Fa-f]{1,8})&?/.exec(rest))) {
      const n = parseInt(m[1], 16)
      out.push({ t: 'num', v: m[0], n: m[1].length <= 4 && n > 0x7fff ? n - 0x10000 : n | 0 })
      i += m[0].length
    } else if ((m = /^&O([0-7]{1,11})&?/.exec(rest))) {
      out.push({ t: 'num', v: m[0], n: parseInt(m[1], 8) })
      i += m[0].length
    } else if ((m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?[#!@%&^]?/.exec(rest))) {
      out.push({ t: 'num', v: m[0], n: Number(m[0].replace(/[#!@%&^]$/, '')) })
      i += m[0].length
    } else if ((m = /^[A-Za-z][A-Za-z0-9_]*[$%!#@]?/.exec(rest))) {
      out.push({ t: 'id', v: m[0].replace(/[$%!#@]$/, '') })
      i += m[0].length
    } else if (ch === '#' && (m = /^#[^#\n]{1,40}#/.exec(rest))) {
      out.push({ t: 'date', v: m[0] })
      i += m[0].length
    } else if ((m = /^(<=|>=|<>|:=)/.exec(rest))) {
      out.push({ t: 'op', v: m[0] })
      i += 2
    } else if ('+-*/\\^&=<>(),.;:#'.includes(ch)) {
      out.push({ t: 'op', v: ch })
      i++
    } else return null
  }
  return out
}

// ------------------------------------------------------------------ expressions

type Expr =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'nothing' }
  | { k: 'id'; name: string }
  | { k: 'with' }
  | { k: 'member'; obj: Expr; name: string }
  | { k: 'call'; fn: Expr; args: Array<Expr | null> }
  | { k: 'bin'; op: string; l: Expr; r: Expr }
  | { k: 'un'; op: string; e: Expr }
  | { k: 'paren'; e: Expr }
  | { k: 'named'; name: string; e: Expr }

class ParseError extends Error {}

class Parser {
  pos = 0
  constructor(readonly toks: Tok[]) {}
  peek(offset = 0): Tok | undefined { return this.toks[this.pos + offset] }
  done(): boolean { return this.pos >= this.toks.length }
  isOp(v: string, offset = 0): boolean { const t = this.peek(offset); return !!t && t.t === 'op' && t.v === v }
  isWord(v: string, offset = 0): boolean { const t = this.peek(offset); return !!t && t.t === 'id' && t.v.toLowerCase() === v }
  take(): Tok {
    const t = this.toks[this.pos++]
    if (!t) throw new ParseError('unexpected end')
    return t
  }
  expectOp(v: string): void {
    if (!this.isOp(v)) throw new ParseError(`expected ${v}`)
    this.pos++
  }
  expectWord(v: string): void {
    if (!this.isWord(v)) throw new ParseError(`expected ${v}`)
    this.pos++
  }

  expr(): Expr { return this.imp() }
  private binary(next: () => Expr, ops: string[], words: string[]): Expr {
    let l = next()
    for (;;) {
      const t = this.peek()
      if (!t) return l
      const op = t.t === 'op' && ops.includes(t.v) ? t.v : t.t === 'id' && words.includes(t.v.toLowerCase()) ? t.v.toLowerCase() : null
      if (!op) return l
      this.pos++
      l = { k: 'bin', op, l, r: next() }
    }
  }
  private imp(): Expr { return this.binary(() => this.eqv(), [], ['imp']) }
  private eqv(): Expr { return this.binary(() => this.xor(), [], ['eqv']) }
  private xor(): Expr { return this.binary(() => this.or(), [], ['xor']) }
  private or(): Expr { return this.binary(() => this.and(), [], ['or', 'orelse']) }
  private and(): Expr { return this.binary(() => this.not(), [], ['and', 'andalso']) }
  private not(): Expr {
    if (this.isWord('not')) {
      this.pos++
      return { k: 'un', op: 'not', e: this.not() }
    }
    return this.compare()
  }
  private compare(): Expr { return this.binary(() => this.concat(), ['=', '<>', '<', '>', '<=', '>='], ['is', 'like']) }
  private concat(): Expr { return this.binary(() => this.additive(), ['&'], []) }
  private additive(): Expr { return this.binary(() => this.mod(), ['+', '-'], []) }
  private mod(): Expr { return this.binary(() => this.intdiv(), [], ['mod']) }
  private intdiv(): Expr { return this.binary(() => this.mult(), ['\\'], []) }
  private mult(): Expr { return this.binary(() => this.unary(), ['*', '/'], []) }
  private unary(): Expr {
    if (this.isOp('-') || this.isOp('+')) {
      const op = this.take().v
      return { k: 'un', op, e: this.unary() }
    }
    return this.power()
  }
  private power(): Expr {
    const base = this.postfix()
    if (this.isOp('^')) {
      this.pos++
      return { k: 'bin', op: '^', l: base, r: this.unary() }
    }
    return base
  }
  postfix(): Expr {
    let e = this.primary()
    for (;;) {
      if (this.isOp('.') && this.peek(1)?.t === 'id') {
        this.pos++
        e = { k: 'member', obj: e, name: this.take().v }
      } else if (this.isOp('(')) {
        e = { k: 'call', fn: e, args: this.args() }
      } else return e
    }
  }
  /** Tokens a postfix expression (a target such as Range("A1").Value) takes from here; 0 when none. */
  postfixLength(): number {
    const start = this.pos
    try {
      this.postfix()
      return this.pos - start
    } catch {
      return 0
    } finally {
      this.pos = start
    }
  }
  /** One argument, which must use every token. */
  argAll(): Expr {
    const e = this.arg()
    if (!this.done()) throw new ParseError(`unexpected ${this.peek()!.v}`)
    return e
  }
  args(): Array<Expr | null> {
    this.expectOp('(')
    const out: Array<Expr | null> = []
    if (this.isOp(')')) {
      this.pos++
      return out
    }
    for (;;) {
      if (this.isOp(',') || this.isOp(')')) out.push(null)
      else out.push(this.arg())
      if (this.isOp(',')) {
        this.pos++
        continue
      }
      this.expectOp(')')
      return out
    }
  }
  arg(): Expr {
    if (this.peek()?.t === 'id' && this.isOp(':=', 1)) {
      const name = this.take().v
      this.pos++
      return { k: 'named', name, e: this.expr() }
    }
    return this.expr()
  }
  private primary(): Expr {
    const t = this.take()
    if (t.t === 'num') return { k: 'num', v: t.n ?? Number(t.v) }
    if (t.t === 'str') return { k: 'str', v: t.v }
    if (t.t === 'date') throw new ParseError('date literals are not supported')
    if (t.t === 'op' && t.v === '(') {
      const e = this.expr()
      this.expectOp(')')
      return { k: 'paren', e }
    }
    if (t.t === 'op' && t.v === '.' && this.peek()?.t === 'id') return { k: 'member', obj: { k: 'with' }, name: this.take().v }
    if (t.t === 'id') {
      const lower = t.v.toLowerCase()
      if (lower === 'true' || lower === 'false') return { k: 'bool', v: lower === 'true' }
      if (lower === 'nothing' || lower === 'empty' || lower === 'null') return { k: 'nothing' }
      if (lower === 'new') throw new ParseError('New objects are not supported')
      return { k: 'id', name: t.v }
    }
    throw new ParseError(`unexpected ${t.v}`)
  }
}

// ------------------------------------------------------------------ code generation helpers

type Kind = 'range' | 'sheet' | 'workbook' | 'sheets' | 'value' | 'app'
interface Code { code: string; kind: Kind; simple?: boolean; literal?: 'num' | 'str'; text?: boolean }

class NotConverted extends Error {}

const RESERVED = new Set(('break case catch class const continue debugger default delete do else enum export extends false finally for function if import in instanceof new null return super switch this throw true try typeof var void while with yield let static implements interface package private protected public await async arguments eval undefined nan infinity globalthis self window fetch workbook console main object array string number math json promise error date function symbol reflect proxy constructor prototype __proto__ notconverted vbacolor vbaresize vbaright vbalastrow vbaround vbaworksheetfunction vbastr').split(' '))

function safeName(name: string): string {
  if (!/^[A-Za-z][A-Za-z0-9_]*$/.test(name)) throw new NotConverted(`the name "${oneLine(name).slice(0, 40)}" is not usable`)
  return RESERVED.has(name.toLowerCase()) || name.startsWith('__') ? `${name}_` : name
}

const jsString = (s: string) => JSON.stringify(s)
const jsNumber = (n: number) => (Number.isFinite(n) ? String(n) : '0')

const COLOURS: Record<string, number> = { vbblack: 0x000000, vbred: 0x0000ff, vbgreen: 0x00ff00, vbyellow: 0x00ffff, vbblue: 0xff0000, vbmagenta: 0xff00ff, vbcyan: 0xffff00, vbwhite: 0xffffff }
const CONSTANTS: Record<string, string> = {
  vbcrlf: jsString('\n'), vbnewline: jsString('\n'), vbcr: jsString('\n'), vblf: jsString('\n'), vbtab: jsString('\t'), vbnullstring: jsString(''),
  vbok: '1', vbcancel: '2', vbyes: '6', vbno: '7', vbokonly: '0', vbinformation: '64', vbexclamation: '48', vbcritical: '16', vbquestion: '32',
  xlup: '-4162', xldown: '-4121', xltoleft: '-4159', xltoright: '-4161',
  xlleft: jsString('left'), xlcenter: jsString('center'), xlright: jsString('right'), xlgeneral: jsString('general'),
}
const ALIGN: Record<string, string> = { xlleft: 'left', xlcenter: 'center', xlright: 'right', xlgeneral: 'general', xlhalignleft: 'left', xlhaligncenter: 'center', xlhalignright: 'right' }

/** Application settings that have no meaning in a script: dropped with a note. */
const IGNORED_SETTINGS = new Set(['screenupdating', 'displayalerts', 'enableevents', 'calculation', 'statusbar', 'cursor', 'displaystatusbar', 'cutcopymode', 'askToupdatelinks'.toLowerCase()])

/** Statements and calls the translator never converts (no equivalent in a sandboxed script, or unsafe). */
const UNSUPPORTED_WORDS: Record<string, string> = {
  shell: 'starting programs is not possible in scripts',
  createobject: 'COM objects do not exist in scripts',
  getobject: 'COM objects do not exist in scripts',
  declare: 'system library calls are not possible in scripts',
  urldownloadtofile: 'downloads are not converted (scripts reach the network only when you allow it, with fetch)',
  environ: 'environment variables are not available to scripts',
  kill: 'file operations are not available to scripts',
  filecopy: 'file operations are not available to scripts',
  mkdir: 'file operations are not available to scripts',
  rmdir: 'file operations are not available to scripts',
  chdir: 'file operations are not available to scripts',
  chdrive: 'file operations are not available to scripts',
  dir: 'file operations are not available to scripts',
  open: 'file I/O is not available to scripts',
  close: 'file I/O is not available to scripts',
  print: 'file I/O is not available to scripts',
  input: 'file I/O is not available to scripts',
  write: 'file I/O is not available to scripts',
  line: 'file I/O is not available to scripts',
  freefile: 'file I/O is not available to scripts',
  eof: 'file I/O is not available to scripts',
  lof: 'file I/O is not available to scripts',
  sendkeys: 'sending keystrokes is not possible in scripts',
  appactivate: 'switching applications is not possible in scripts',
  callbyname: 'calling members by name at run time is not converted',
  executeexcel4macro: 'Excel 4 macros are not converted',
  evaluate: 'Evaluate is not converted',
  macscript: 'AppleScript is not available to scripts',
  applescripttask: 'AppleScript is not available to scripts',
  workbooks: 'opening or creating other workbooks is not possible in scripts',
  run: 'Application.Run is not converted: call the macro directly',
  ontime: 'scheduled macros are not converted',
  vbproject: 'changing VBA code is not converted',
  inputbox: 'scripts cannot ask for input while they run',
  userform: 'user forms are not converted',
  saveas: 'saving is done by the app, not by scripts',
  savecopyas: 'saving is done by the app, not by scripts',
  save: 'saving is done by the app, not by scripts',
  printout: 'printing is done by the app, not by scripts',
  doevents: 'not needed in scripts',
  goto: 'GoTo has no equivalent in scripts',
  gosub: 'GoSub has no equivalent in scripts',
  resume: 'error handling with Resume has no equivalent; use try/catch by hand',
  on: 'On Error / On … GoTo have no equivalent; use try/catch by hand',
  error: 'raising errors with Error is not converted',
  stop: 'Stop has no equivalent',
  end: 'End (stop everything) has no equivalent',
  lib: 'system library calls are not possible in scripts',
  get: 'file I/O is not available to scripts',
  put: 'file I/O is not available to scripts',
  seek: 'file I/O is not available to scripts',
  lock: 'file I/O is not available to scripts',
  unlock: 'file I/O is not available to scripts',
  reset: 'file I/O is not available to scripts',
  name: '',
  beep: 'Beep has no equivalent',
  load: 'user forms are not converted',
  unload: 'user forms are not converted',
  raiseevent: 'events are not converted',
  event: 'events are not converted',
  implements: 'interfaces are not converted',
  property: 'properties are not converted',
  type: 'user-defined types are not converted',
  enum: 'enumerations are not converted',
  savesetting: 'the registry is not available to scripts',
  getsetting: 'the registry is not available to scripts',
  deletesetting: 'the registry is not available to scripts',
  shellexecute: 'starting programs is not possible in scripts',
  application_run: '',
}

// ------------------------------------------------------------------ the module translator

interface Proc {
  name: string
  js: string
  kind: 'sub' | 'function'
  params: string[]
  line: number
}

interface Statement {
  text: string
  line: number
  comment: string | null
}

interface Frame { kind: 'if' | 'for' | 'foreach' | 'do' | 'while' | 'select' | 'with'; line: number; extra?: string; selected?: boolean }

interface VarInfo { js: string; kind: Kind | 'array' }

export function convertModule(module: { name: string; source: string }): ConvertedModule {
  return new ModuleTranslator(module.name, module.source).run()
}

class ModuleTranslator {
  private readonly out: string[] = []
  private readonly warnings: ConvertWarning[] = []
  private readonly procs = new Map<string, Proc>()
  private readonly moduleVars = new Map<string, VarInfo>()
  private readonly helpers = new Set<string>()
  private converted = 0
  private notConvertedCount = 0
  // per procedure
  private proc: Proc | null = null
  private vars = new Map<string, VarInfo>()
  private implicit = new Map<string, string>()
  private frames: Frame[] = []
  private withs: string[] = []
  private temp = 0
  private body: string[] = []
  private indent = 1

  constructor(private readonly moduleName: string, private readonly source: string) {}

  run(): ConvertedModule {
    const statements = this.statements()
    // First pass: the procedures (calls need to know Subs from Functions).
    for (const s of statements) {
      const header = this.procHeader(s.text)
      if (header && !this.procs.has(header.name.toLowerCase())) {
        try {
          this.procs.set(header.name.toLowerCase(), { name: header.name, js: safeName(header.name), kind: header.kind, params: header.params, line: s.line })
        } catch {
          // an unusable name: the procedure is reported when it is reached
        }
      }
    }
    const moduleLines: string[] = []
    let skipUntil: RegExp | null = null
    let skipLine = 0
    for (const s of statements) {
      const text = s.text.trim()
      if (skipUntil) {
        if (skipUntil.test(text)) skipUntil = null
        this.out.push(`// NOT CONVERTED (line ${s.line}): ${oneLine(text)}`)
        continue
      }
      if (!this.proc) {
        if (!text) {
          if (s.comment !== null) this.out.push(`// ${oneLine(s.comment)}`)
          continue
        }
        if (/^(attribute|option|def(int|lng|str|bool|dbl|sng|cur|date|obj|var|byte))\b/i.test(text)) continue
        const header = this.procHeader(text)
        if (header) {
          this.startProc(header, s)
          continue
        }
        const blockKind = /^(?:(?:public|private|friend)\s+)?(type|enum|property\s+(?:get|let|set))\b/i.exec(text)
        if (blockKind) {
          const kind = blockKind[1].split(/\s+/)[0].toLowerCase()
          skipUntil = new RegExp(`^end\\s+${kind}\\b`, 'i')
          skipLine = s.line
          this.warn(s, 'not-converted', kind === 'property' ? 'Property procedures are not converted.' : `${kind === 'type' ? 'User-defined types' : 'Enumerations'} are not converted.`)
          this.out.push(`// NOT CONVERTED (line ${s.line}): ${oneLine(text)}`)
          continue
        }
        const decl = /^(?:public|private|global|dim|static)\s+(?!sub\b|function\b)(.*)$/i.exec(text)
        const constant = /^(?:(?:public|private|global)\s+)?const\s+(.*)$/i.exec(text)
        try {
          if (/\bdeclare\b/i.test(text)) throw new NotConverted(UNSUPPORTED_WORDS.declare)
          if (constant) {
            moduleLines.push(...this.constants(constant[1], true))
            this.converted++
          } else if (decl) {
            moduleLines.push(...this.declare(decl[1], true))
            this.converted++
          } else throw new NotConverted('only declarations can stand outside a Sub or Function')
        } catch (error) {
          this.notConvertedCount++
          moduleLines.push(`// NOT CONVERTED (line ${s.line}): ${oneLine(text)}`)
          this.warn(s, 'not-converted', reasonOf(error))
        }
        continue
      }
      this.statement(s)
    }
    if (skipUntil) this.warn({ text: '', line: skipLine, comment: null }, 'note', 'The block has no End line.')
    if (this.proc) this.finishProc({ text: '', line: statements.length, comment: null }, true)

    const procedures = [...this.procs.values()]
    const entry = procedures.find((p) => p.kind === 'sub' && p.params.length === 0) ?? null
    const head: string[] = []
    const dangers = findDangers(this.moduleName, this.source)
    head.push('/**')
    head.push(` * DRAFT converted from the VBA module "${oneLine(this.moduleName).replace(/\*\//g, '* /')}" (Developer > Macros > Convert VBA Macros).`)
    head.push(' * Nothing has run. Review every line, then run it yourself with Run: the whole run is one undo step.')
    if (this.notConvertedCount) head.push(` * ${this.notConvertedCount} statement${this.notConvertedCount === 1 ? ' was' : 's were'} not converted: search for NOT CONVERTED.`)
    if (dangers.length) head.push(` * Potentially dangerous in Excel (never run here): ${[...new Set(dangers.map((d) => `${oneLine(d.keyword)} (line ${d.line})`))].join(', ').replace(/\*\//g, '* /')}.`)
    if (procedures.length) head.push(` * Macros: ${procedures.map((p) => p.js).join(', ')}.${entry ? ` main runs ${entry.js}; change it to run another.` : ''}`)
    head.push(' * @param {Workbook} workbook')
    head.push(' */')
    const lines = [...head]
    lines.push('async function main(workbook) {')
    if (entry) lines.push(`  await ${entry.js}()`)
    else lines.push(`  console.log(${jsString('This module has no Sub without arguments to run.')})`)
    lines.push('}', '')
    if (moduleLines.length) lines.push(...moduleLines, '')
    lines.push(...this.out)
    const helpers = this.helperCode()
    if (helpers.length) lines.push('', '// Helpers for the converted code', ...helpers)
    const scriptName = `VBA_${this.moduleName.replace(/[^A-Za-z0-9_]/g, '_')}`.slice(0, 64)
    return {
      module: this.moduleName,
      scriptName,
      source: `${lines.join('\n').replace(/\n{3,}/g, '\n\n')}\n`,
      warnings: this.warnings.sort((a, b) => a.line - b.line),
      dangers,
      procedures: procedures.map((p) => p.name),
      entry: entry?.name ?? null,
      converted: this.converted,
      notConverted: this.notConvertedCount,
    }
  }

  // ---------------------------------------------------------------- reading lines

  private statements(): Statement[] {
    const physical = this.source.replace(/\r\n?/g, '\n').split('\n')
    const out: Statement[] = []
    for (let i = 0; i < physical.length; i++) {
      const line = i + 1
      let text = physical[i]
      // Line continuations: " _" at the end joins the next line.
      while (/(^|\s)_\s*$/.test(stripComment(text)) && i + 1 < physical.length) {
        text = `${stripComment(text).replace(/_\s*$/, '')} ${physical[++i].trim()}`
      }
      if (/^\s*attribute\s+vb_/i.test(text)) continue
      const comment = commentOf(text)
      const code = stripComment(text).trim()
      // One-line If: the rest of the line (with its : statements) belongs to it.
      if (/^if\b/i.test(code) && /\bthen\s*\S/i.test(code.replace(/"(?:[^"]|"")*"/g, '""'))) {
        out.push({ text: code, line, comment })
        continue
      }
      const parts = splitStatements(code)
      if (!parts.length) out.push({ text: '', line, comment })
      parts.forEach((part, n) => out.push({ text: part, line, comment: n === parts.length - 1 ? comment : null }))
    }
    return out
  }

  private procHeader(text: string): { name: string; kind: 'sub' | 'function'; params: string[]; paramText: string } | null {
    const m = /^(?:(?:public|private|friend)\s+)?(?:static\s+)?(sub|function)\s+([A-Za-z][A-Za-z0-9_]*)[$%&!#@]?\s*(?:\((.*)\))?\s*(?:as\s+[A-Za-z][A-Za-z0-9_.]*(?:\(\))?)?\s*$/i.exec(text.trim())
    if (!m) return null
    const paramText = m[3] ?? ''
    const params = paramText.trim() ? paramText.split(',').map((p) => p.trim()) : []
    return { name: m[2], kind: m[1].toLowerCase() as 'sub' | 'function', params, paramText }
  }

  // ---------------------------------------------------------------- procedures

  private startProc(header: { name: string; kind: 'sub' | 'function'; params: string[] }, s: Statement): void {
    let proc = this.procs.get(header.name.toLowerCase())
    if (!proc || proc.line !== s.line) {
      // A second procedure of the same name, or an unusable name.
      try {
        proc = { name: header.name, js: safeName(header.name), kind: header.kind, params: [], line: s.line }
      } catch (error) {
        this.warn(s, 'not-converted', reasonOf(error))
        proc = { name: header.name, js: `unnamed${s.line}`, kind: header.kind, params: [], line: s.line }
      }
    }
    this.proc = proc
    this.vars = new Map()
    this.implicit = new Map()
    this.frames = []
    this.withs = []
    this.body = []
    this.indent = 1
    const params: string[] = []
    const comments: string[] = []
    for (const raw of header.params) {
      const m = /^(optional\s+)?(byval\s+|byref\s+)?(paramarray\s+)?([A-Za-z][A-Za-z0-9_]*)[$%&!#@]?(\(\))?(?:\s+as\s+([A-Za-z][A-Za-z0-9_.]*))?(?:\s*=\s*(.+))?$/i.exec(raw)
      if (!m || m[3]) {
        comments.push(`  // NOT CONVERTED (line ${s.line}): argument ${oneLine(raw)}`)
        this.warn(s, 'not-converted', `The argument "${oneLine(raw)}" is not converted.`)
        continue
      }
      let js: string
      try {
        js = safeName(m[4])
      } catch (error) {
        this.warn(s, 'not-converted', reasonOf(error))
        continue
      }
      this.vars.set(m[4].toLowerCase(), { js, kind: kindOfType(m[6]) ?? 'value' })
      let def = ''
      if (m[7]) {
        try {
          def = ` = ${this.value(new Parser(tokensOrThrow(m[7])).expr()).code}`
        } catch {
          def = ''
        }
      }
      params.push(`${js}${def}`)
    }
    proc.params = params
    if (/_(change|selectionchange|calculate|open|beforeclose|activate|deactivate|beforesave|sheetchange)$/i.test(header.name)) this.warn(s, 'note', `${header.name} is an Excel event handler: in a script it runs only when called.`)
    this.out.push(`async function ${proc.js}(${params.join(', ')}) {${s.comment !== null ? ` // ${oneLine(s.comment)}` : ''}`)
    this.body.push(...comments)
    if (proc.kind === 'function') this.vars.set(header.name.toLowerCase(), { js: `${proc.js}_result`, kind: 'value' })
    this.converted++
  }

  private finishProc(s: Statement, missingEnd = false): void {
    const proc = this.proc!
    for (const frame of this.frames.reverse()) {
      this.body.push(`${'  '.repeat(Math.max(1, this.indent - 1))}}`)
      this.warn({ text: '', line: frame.line, comment: null }, 'not-converted', 'This block has no end line.')
    }
    const decls: string[] = []
    if (proc.kind === 'function') decls.push(`  let ${proc.js}_result`)
    if (this.implicit.size) {
      decls.push(`  let ${[...this.implicit.values()].join(', ')}`)
      this.warn({ text: '', line: proc.line, comment: null }, 'note', `Not declared with Dim in ${proc.name}: ${[...this.implicit.values()].join(', ')}. They start empty (undefined), not 0 or "": give them a starting value if the code counts or adds.`)
    }
    this.out.push(...decls, ...this.body)
    if (proc.kind === 'function') this.out.push(`  return ${proc.js}_result`)
    this.out.push('}', '')
    if (missingEnd) this.warn(s, 'note', `${proc.name} has no End ${proc.kind === 'sub' ? 'Sub' : 'Function'} line.`)
    this.proc = null
  }

  // ---------------------------------------------------------------- statements

  private emit(line: string, comment?: string | null): void {
    this.body.push(`${'  '.repeat(this.indent)}${line}${comment ? ` // ${oneLine(comment)}` : ''}`)
  }

  private warn(s: Statement, kind: ConvertWarning['kind'], message: string): void {
    this.warnings.push({ line: s.line, kind, message, text: oneLine(s.text.trim()) })
  }

  private notConverted(s: Statement, error: unknown): void {
    this.notConvertedCount++
    this.emit(`// NOT CONVERTED (line ${s.line}): ${oneLine(s.text.trim())}`)
    this.warn(s, 'not-converted', reasonOf(error))
  }

  /** A block header that cannot be converted: the script stops there when it gets that far. */
  private stopper(s: Statement, error: unknown): string {
    this.notConvertedCount++
    this.helpers.add('notConverted')
    this.warn(s, 'not-converted', reasonOf(error))
    this.emit(`// NOT CONVERTED (line ${s.line}): ${oneLine(s.text.trim())}`)
    return `notConverted(${s.line})`
  }

  private statement(s: Statement): void {
    const text = s.text.trim()
    if (!text) {
      if (s.comment !== null) this.emit(`// ${oneLine(s.comment)}`)
      else if (this.body.length && this.body[this.body.length - 1].trim()) this.body.push('')
      return
    }
    if (/^end\s+(sub|function)\b/i.test(text)) {
      this.finishProc(s)
      return
    }
    const first = /^[A-Za-z]+/.exec(text)?.[0].toLowerCase() ?? ''
    try {
      // Words that make a whole statement unconvertible, wherever they appear.
      const toks = tokenize(text)
      if (!toks) throw new NotConverted('the line could not be read')
      this.refuse(toks, first)
      switch (first) {
        case 'dim': case 'static': case 'private': case 'public': {
          const m = /^(?:dim|static|private|public)\s+(.*)$/i.exec(text)!
          for (const line of this.declare(m[1], false)) this.emit(line.trim(), s.comment)
          break
        }
        case 'redim': this.redim(text, s); break
        case 'const': for (const line of this.constants(text.replace(/^const\s+/i, ''), false)) this.emit(line.trim(), s.comment); break
        case 'set': case 'let': this.assignment(new Parser(toks.slice(1)), s, first === 'set'); break
        case 'if': this.ifStatement(text, toks, s); return
        case 'elseif': this.elseIf(toks, s); return
        case 'else': this.elseStatement(s, toks); return
        case 'for': this.forStatement(toks, s); return
        case 'next': this.close(['for', 'foreach'], s); return
        case 'do': this.doStatement(toks, s); return
        case 'loop': this.loopStatement(toks, s); return
        case 'while': this.whileStatement(toks, s); return
        case 'wend': this.close(['while'], s); return
        case 'select': this.selectStatement(toks, s); return
        case 'case': this.caseStatement(toks, s); return
        case 'with': this.withStatement(toks, s); return
        case 'end': this.endStatement(toks, s); return
        case 'exit': this.exitStatement(toks, s); break
        case 'call': this.callStatement(new Parser(toks.slice(1)), s); break
        case 'debug': this.debugPrint(toks, s); break
        default: this.expressionStatement(toks, s)
      }
      this.converted++
    } catch (error) {
      // Anything (including a bug or a stack overflow on hostile input) leaves the line unconverted.
      if (/^(if|elseif|for|do|while|select|case|with)\b/i.test(text) && !(first === 'if' && /\bthen\s*\S/i.test(text))) this.blockFallback(first, s, error)
      else this.notConverted(s, error)
    }
  }

  /** Keeps block structure balanced when a block line itself cannot be converted. */
  private blockFallback(first: string, s: Statement, error: unknown): void {
    switch (first) {
      case 'if': this.openBlock({ kind: 'if', line: s.line }, `if (${this.stopper(s, error)}) {`); break
      case 'elseif': this.reopen('if', s, `} else if (${this.stopper(s, error)}) {`); break
      case 'for': this.openBlock({ kind: 'for', line: s.line }, `while (${this.stopper(s, error)}) {`); break
      case 'do': this.openBlock({ kind: 'do', line: s.line, extra: 'while' }, `while (${this.stopper(s, error)}) {`); break
      case 'while': this.openBlock({ kind: 'while', line: s.line }, `while (${this.stopper(s, error)}) {`); break
      case 'select': this.openBlock({ kind: 'select', line: s.line, extra: this.stopper(s, error) }, null); break
      case 'with': {
        const v = `__with${++this.temp}`
        this.emit(`const ${v} = ${this.stopper(s, error)}`)
        this.withs.push(v)
        this.withKinds.push('range')
        this.frames.push({ kind: 'with', line: s.line })
        break
      }
      case 'case': this.reopen('select', s, `} else if (${this.stopper(s, error)}) {`, true); break
      default: this.notConverted(s, error)
    }
  }

  private refuse(toks: Tok[], first: string): void {
    const ids = toks.filter((t) => t.t === 'id').map((t) => t.v.toLowerCase())
    if (toks.some((t) => t.t === 'op' && t.v === '#')) throw new NotConverted(UNSUPPORTED_WORDS.open)
    // Words checked only as the statement's first word (they are ordinary names elsewhere).
    const leading = new Set(['open', 'close', 'print', 'input', 'write', 'line', 'get', 'put', 'seek', 'lock', 'unlock', 'reset', 'name', 'beep', 'load', 'unload', 'raiseevent', 'event', 'implements', 'on', 'resume', 'goto', 'gosub', 'stop', 'error'])
    if (leading.has(first)) {
      if (first === 'name' && ids.includes('as')) throw new NotConverted('renaming files is not available to scripts')
      if (first !== 'name') throw new NotConverted(UNSUPPORTED_WORDS[first] || `${first} is not converted`)
    }
    if (first === 'end' && toks.length === 1) throw new NotConverted(UNSUPPORTED_WORDS.end)
    // A label ("Retry:") ends with a colon: GoTo targets.
    if (toks.length === 2 && toks[0].t === 'id' && toks[1].t === 'op' && toks[1].v === ':') throw new NotConverted('labels (GoTo targets) are not converted')
    const anywhere = ['shell', 'createobject', 'getobject', 'declare', 'urldownloadtofile', 'environ', 'kill', 'filecopy', 'mkdir', 'rmdir', 'chdir', 'chdrive', 'dir', 'freefile', 'eof', 'lof', 'sendkeys', 'appactivate', 'callbyname', 'executeexcel4macro', 'evaluate', 'macscript', 'applescripttask', 'workbooks', 'ontime', 'vbproject', 'inputbox', 'saveas', 'savecopyas', 'printout', 'doevents', 'savesetting', 'getsetting', 'deletesetting', 'shellexecute', 'lib']
    for (const word of anywhere) if (ids.includes(word) && !this.isLocalName(word)) throw new NotConverted(UNSUPPORTED_WORDS[word])
    for (let i = 0; i + 2 < toks.length; i++) {
      if (toks[i].t === 'id' && toks[i].v.toLowerCase() === 'application' && toks[i + 1].v === '.' && toks[i + 2].t === 'id' && toks[i + 2].v.toLowerCase() === 'run') throw new NotConverted(UNSUPPORTED_WORDS.run)
      if (toks[i + 1].v === '.' && toks[i + 2].t === 'id' && /^(save|show)$/i.test(toks[i + 2].v) && toks[i].t === 'id' && !/^(range|cells)$/i.test(toks[i].v)) throw new NotConverted(toks[i + 2].v.toLowerCase() === 'save' ? UNSUPPORTED_WORDS.save : UNSUPPORTED_WORDS.userform)
    }
  }

  private isLocalName(word: string): boolean {
    return this.vars.has(word) || this.moduleVars.has(word) || this.procs.has(word)
  }

  // ---- declarations

  private declare(text: string, moduleLevel: boolean): string[] {
    const out: string[] = []
    for (const part of splitTopLevel(text)) {
      const m = /^(?:withevents\s+)?([A-Za-z][A-Za-z0-9_]*)[$%&!#@]?(?:\(([^)]*)\))?(?:\s+as\s+(new\s+)?([A-Za-z][A-Za-z0-9_.]*)(?:\s*\*\s*\d+)?)?$/i.exec(part.trim())
      if (!m) throw new NotConverted(`the declaration "${oneLine(part.trim())}" is not converted`)
      if (m[3]) throw new NotConverted('New objects are not supported')
      const js = safeName(m[1])
      const type = (m[4] ?? '').toLowerCase()
      const kind = kindOfType(type)
      const target = moduleLevel ? this.moduleVars : this.vars
      if (m[2] !== undefined) {
        target.set(m[1].toLowerCase(), { js, kind: 'array' })
        const bounds = m[2].trim()
        if (!bounds) out.push(`let ${js} = []`)
        else {
          const size = this.arraySize(bounds)
          out.push(`let ${js} = Array.from({ length: ${size} }, () => ${initialValue(type)})`)
        }
        continue
      }
      target.set(m[1].toLowerCase(), { js, kind: kind ?? 'value' })
      out.push(kind && kind !== 'value' ? `let ${js} = null` : `let ${js} = ${initialValue(type)}`)
    }
    return out
  }

  private arraySize(bounds: string): string {
    if (bounds.includes(',')) throw new NotConverted('arrays with more than one dimension are not converted')
    const m = /^(.+?)\s+to\s+(.+)$/i.exec(bounds)
    const upper = this.value(new Parser(tokensOrThrow(m ? m[2] : bounds)).expr())
    if (m) {
      const lower = this.value(new Parser(tokensOrThrow(m[1])).expr())
      if (lower.code !== '0') throw new NotConverted('arrays that do not start at 0 are not converted')
    }
    return upper.literal === 'num' ? jsNumber(Number(upper.code) + 1) : `(${upper.code}) + 1`
  }

  private redim(text: string, s: Statement): void {
    const m = /^redim\s+(preserve\s+)?([A-Za-z][A-Za-z0-9_]*)\s*\((.*)\)(?:\s+as\s+([A-Za-z][A-Za-z0-9_]*))?$/i.exec(text)
    if (!m) throw new NotConverted('this ReDim is not converted')
    const known = this.vars.get(m[2].toLowerCase()) ?? this.moduleVars.get(m[2].toLowerCase())
    const js = known?.js ?? safeName(m[2])
    if (!known) this.vars.set(m[2].toLowerCase(), { js, kind: 'array' })
    const size = this.arraySize(m[3].trim())
    if (m[1]) this.emit(`${js}.length = ${size}`, s.comment)
    else this.emit(`${known ? '' : 'let '}${js} = Array.from({ length: ${size} }, () => ${initialValue((m[4] ?? '').toLowerCase())})`, s.comment)
  }

  private constants(text: string, moduleLevel: boolean): string[] {
    const out: string[] = []
    for (const part of splitTopLevel(text)) {
      const m = /^([A-Za-z][A-Za-z0-9_]*)[$%&!#@]?(?:\s+as\s+[A-Za-z]+)?\s*=\s*(.+)$/i.exec(part.trim())
      if (!m) throw new NotConverted('this Const is not converted')
      const js = safeName(m[1])
      const value = this.value(new Parser(tokensOrThrow(m[2])).expr())
      ;(moduleLevel ? this.moduleVars : this.vars).set(m[1].toLowerCase(), { js, kind: 'value' })
      out.push(`const ${js} = ${value.code}`)
    }
    return out
  }

  // ---- blocks

  private openBlock(frame: Frame, line: string | null, comment?: string | null): void {
    if (line !== null) this.emit(line, comment)
    this.frames.push(frame)
    if (line !== null) this.indent++
  }

  private reopen(kind: Frame['kind'], s: Statement, line: string, caseLine = false): void {
    const frame = this.frames[this.frames.length - 1]
    if (!frame || frame.kind !== kind) throw new NotConverted(`${s.text.trim().split(/\s+/)[0]} without a matching ${kind === 'if' ? 'If' : 'Select Case'}`)
    if (caseLine && !frame.selected) {
      this.emit(line.replace(/^\} else /, ''), s.comment)
      frame.selected = true
      this.indent++
      return
    }
    this.indent--
    this.emit(line, s.comment)
    this.indent++
  }

  private close(kinds: Array<Frame['kind']>, s: Statement, tail?: string): void {
    const frame = this.frames[this.frames.length - 1]
    if (!frame || !kinds.includes(frame.kind)) throw new NotConverted('this line has no matching block start')
    this.frames.pop()
    if (frame.kind === 'with') {
      this.withs.pop()
      this.withKinds.pop()
      this.converted++
      if (s.comment) this.emit(`// ${oneLine(s.comment)}`)
      return
    }
    if (frame.kind === 'select' && !frame.selected) {
      this.converted++
      return
    }
    this.indent--
    this.emit(tail ?? '}', s.comment)
    this.converted++
  }

  private ifStatement(text: string, toks: Tok[], s: Statement): void {
    const thenAt = toks.findIndex((t) => t.t === 'id' && t.v.toLowerCase() === 'then')
    if (thenAt < 0) throw new NotConverted('If without Then')
    const cond = this.condition(toks.slice(1, thenAt))
    const rest = toks.slice(thenAt + 1)
    if (!rest.length) {
      this.openBlock({ kind: 'if', line: s.line }, `if (${cond}) {`, s.comment)
      this.converted++
      return
    }
    // One-line If: "If c Then a: b Else c"
    const code = text.replace(/^[\s\S]*?\bthen\b/i, '')
    const [thenPart, elsePart] = splitElse(code)
    this.emit(`if (${cond}) {`, s.comment)
    this.indent++
    for (const part of splitStatements(thenPart)) this.statement({ text: part, line: s.line, comment: null })
    this.indent--
    if (elsePart !== null) {
      this.emit('} else {')
      this.indent++
      for (const part of splitStatements(elsePart)) this.statement({ text: part, line: s.line, comment: null })
      this.indent--
    }
    this.emit('}')
    this.converted++
  }

  private elseIf(toks: Tok[], s: Statement): void {
    const thenAt = toks.findIndex((t) => t.t === 'id' && t.v.toLowerCase() === 'then')
    if (thenAt < 0) throw new NotConverted('ElseIf without Then')
    this.reopen('if', s, `} else if (${this.condition(toks.slice(1, thenAt))}) {`)
    this.converted++
  }

  private elseStatement(s: Statement, toks: Tok[]): void {
    if (toks.length > 1) throw new NotConverted('a statement after Else on the same line is not converted')
    this.reopen('if', s, '} else {')
    this.converted++
  }

  private endStatement(toks: Tok[], s: Statement): void {
    const what = toks[1]?.v.toLowerCase()
    if (what === 'if') this.close(['if'], s)
    else if (what === 'select') this.close(['select'], s)
    else if (what === 'with') this.close(['with'], s)
    else throw new NotConverted(`End ${toks[1]?.v ?? ''} is not converted`)
  }

  private forStatement(toks: Tok[], s: Statement): void {
    if (toks[1]?.t === 'id' && toks[1].v.toLowerCase() === 'each') {
      const inAt = toks.findIndex((t, i) => i > 2 && t.t === 'id' && t.v.toLowerCase() === 'in')
      if (inAt !== 3 || toks[2].t !== 'id') throw new NotConverted('For Each needs "For Each item In collection"')
      const collection = this.expr(new Parser(toks.slice(inAt + 1)))
      const item = this.variable(toks[2].v, collection.kind === 'sheets' ? 'sheet' : 'range')
      if (collection.kind === 'sheets') {
        this.openBlock({ kind: 'foreach', line: s.line }, `for (${item} of await workbook.getWorksheets()) {`, s.comment)
      } else if (collection.kind === 'range') {
        const n = ++this.temp
        const r = `__range${n}`
        this.emit(`const ${r} = ${collection.code}`, s.comment)
        this.emit(`const __rows${n} = await ${r}.getRowCount(), __columns${n} = await ${r}.getColumnCount()`)
        this.emit(`for (let __i${n} = 0; __i${n} < __rows${n} * __columns${n}; __i${n}++) {`)
        this.frames.push({ kind: 'foreach', line: s.line })
        this.indent++
        this.emit(`${item} = ${r}.getCell(Math.floor(__i${n} / __columns${n}), __i${n} % __columns${n})`)
      } else {
        const known = this.vars.get(toks[inAt + 1]?.v.toLowerCase() ?? '') ?? this.moduleVars.get(toks[inAt + 1]?.v.toLowerCase() ?? '')
        if (known?.kind !== 'array' || toks.length !== inAt + 2) throw new NotConverted('For Each works over a Range, the worksheets or an array here')
        this.openBlock({ kind: 'foreach', line: s.line }, `for (${item} of ${known.js}) {`, s.comment)
      }
      this.converted++
      return
    }
    const eq = toks.findIndex((t) => t.t === 'op' && t.v === '=')
    const toAt = toks.findIndex((t, i) => i > eq && t.t === 'id' && t.v.toLowerCase() === 'to')
    if (eq !== 2 || toks[1].t !== 'id' || toAt < 0) throw new NotConverted('For needs "For i = start To end"')
    const stepAt = toks.findIndex((t, i) => i > toAt && t.t === 'id' && t.v.toLowerCase() === 'step')
    const v = this.variable(toks[1].v, 'value')
    const start = this.value(this.parseAll(toks.slice(eq + 1, toAt)))
    const end = this.value(this.parseAll(toks.slice(toAt + 1, stepAt < 0 ? undefined : stepAt)))
    const step = stepAt < 0 ? null : this.value(this.parseAll(toks.slice(stepAt + 1)))
    const n = ++this.temp
    const endVar = end.literal === 'num' || /^[A-Za-z_$][\w$]*$/.test(end.code) ? end.code : `__end${n}`
    if (endVar !== end.code) this.emit(`const ${endVar} = ${end.code}`)
    let header: string
    if (!step) header = `for (${v} = ${start.code}; ${v} <= ${endVar}; ${v}++) {`
    else if (step.literal === 'num') {
      const k = Number(step.code)
      header = `for (${v} = ${start.code}; ${v} ${k < 0 ? '>=' : '<='} ${endVar}; ${v} += ${k}) {`
    } else {
      this.emit(`const __step${n} = ${step.code}`)
      header = `for (${v} = ${start.code}; __step${n} >= 0 ? ${v} <= ${endVar} : ${v} >= ${endVar}; ${v} += __step${n}) {`
    }
    this.openBlock({ kind: 'for', line: s.line }, header, s.comment)
    this.converted++
  }

  private doStatement(toks: Tok[], s: Statement): void {
    const word = toks[1]?.v.toLowerCase()
    if (!toks[1]) {
      this.openBlock({ kind: 'do', line: s.line, extra: 'do' }, 'do {', s.comment)
    } else if (word === 'while' || word === 'until') {
      const cond = this.condition(toks.slice(2))
      this.openBlock({ kind: 'do', line: s.line, extra: 'while' }, `while (${word === 'until' ? `!(${cond})` : cond}) {`, s.comment)
    } else throw new NotConverted('Do needs While or Until')
    this.converted++
  }

  private loopStatement(toks: Tok[], s: Statement): void {
    const frame = this.frames[this.frames.length - 1]
    if (!frame || frame.kind !== 'do') throw new NotConverted('Loop without Do')
    const word = toks[1]?.v.toLowerCase()
    const isDo = frame.extra === 'do'
    if (!toks[1]) this.close(['do'], s, isDo ? '} while (true)' : '}')
    else if (word === 'while' || word === 'until') {
      if (!isDo) {
        this.notConvertedCount++
        this.warn(s, 'not-converted', 'A loop with conditions at both ends is not converted: the Loop condition is left out.')
        this.close(['do'], s, `} // NOT CONVERTED (line ${s.line}): ${oneLine(s.text.trim())}`)
        return
      }
      const cond = this.condition(toks.slice(2))
      this.close(['do'], s, `} while (${word === 'until' ? `!(${cond})` : cond})`)
    } else throw new NotConverted('Loop needs While or Until')
  }

  private whileStatement(toks: Tok[], s: Statement): void {
    this.openBlock({ kind: 'while', line: s.line }, `while (${this.condition(toks.slice(1))}) {`, s.comment)
    this.converted++
  }

  private selectStatement(toks: Tok[], s: Statement): void {
    if (!toks[1] || toks[1].v.toLowerCase() !== 'case') throw new NotConverted('Select needs Case')
    const subject = this.value(this.parseAll(toks.slice(2)))
    const v = `__select${++this.temp}`
    this.emit(`const ${v} = ${subject.code}`, s.comment)
    this.frames.push({ kind: 'select', line: s.line, extra: v })
    this.converted++
  }

  private caseStatement(toks: Tok[], s: Statement): void {
    const frame = this.frames[this.frames.length - 1]
    if (!frame || frame.kind !== 'select') throw new NotConverted('Case outside Select Case')
    const subject = frame.extra!
    if (toks[1]?.t === 'id' && toks[1].v.toLowerCase() === 'else') {
      if (!frame.selected) {
        this.emit('{', s.comment)
        frame.selected = true
        this.indent++
      } else this.reopen('select', s, '} else {')
      this.converted++
      return
    }
    const tests: string[] = []
    for (const part of splitTokens(toks.slice(1))) {
      if (part[0]?.t === 'id' && part[0].v.toLowerCase() === 'is') {
        const op = part[1]
        if (!op || op.t !== 'op' || !['=', '<>', '<', '>', '<=', '>='].includes(op.v)) throw new NotConverted('this Case Is is not converted')
        const right = this.value(this.parseAll(part.slice(2)))
        tests.push(`${subject} ${op.v === '=' ? '==' : op.v === '<>' ? '!=' : op.v} ${wrap(right)}`)
        continue
      }
      const toAt = part.findIndex((t) => t.t === 'id' && t.v.toLowerCase() === 'to')
      if (toAt > 0) {
        const lo = this.value(this.parseAll(part.slice(0, toAt)))
        const hi = this.value(this.parseAll(part.slice(toAt + 1)))
        tests.push(`(${subject} >= ${wrap(lo)} && ${subject} <= ${wrap(hi)})`)
        continue
      }
      tests.push(`${subject} == ${wrap(this.value(this.parseAll(part)))}`)
    }
    if (!tests.length) throw new NotConverted('empty Case')
    const test = tests.length === 1 && /^\(.*\)$/.test(tests[0]) ? tests[0].slice(1, -1) : tests.join(' || ')
    this.reopen('select', s, `} else if (${test}) {`, true)
    this.converted++
  }

  private withStatement(toks: Tok[], s: Statement): void {
    const target = this.gen(this.parseAll(toks.slice(1)))
    if (target.kind === 'value') throw new NotConverted('With works on a Range or a worksheet here')
    const v = `__with${++this.temp}`
    this.emit(`const ${v} = ${target.code}`, s.comment)
    this.withs.push(v)
    this.frames.push({ kind: 'with', line: s.line, extra: target.kind })
    this.withKinds.push(target.kind)
    this.converted++
  }

  private withKinds: Kind[] = []

  private exitStatement(toks: Tok[], s: Statement): void {
    const what = toks[1]?.v.toLowerCase()
    const proc = this.proc!
    if (what === 'sub') this.emit('return', s.comment)
    else if (what === 'function') this.emit(`return ${proc.js}_result`, s.comment)
    else if (what === 'for' || what === 'do') this.emit('break', s.comment)
    else throw new NotConverted(`Exit ${toks[1]?.v ?? ''} is not converted`)
  }

  private debugPrint(toks: Tok[], s: Statement): void {
    if (!(toks[1]?.v === '.' && toks[2]?.t === 'id' && toks[2].v.toLowerCase() === 'print')) throw new NotConverted('only Debug.Print is converted')
    const parts = splitTokens(toks.slice(3), [',', ';']).filter((p) => p.length)
    this.emit(`console.log(${parts.map((p) => this.value(this.parseAll(p)).code).join(', ')})`, s.comment)
  }

  // ---- assignments and calls

  private assignment(p: Parser, s: Statement, isSet: boolean): void {
    const eq = topLevelIndex(p.toks, '=')
    if (eq < 1) throw new NotConverted('expected an assignment')
    const target = new Parser(p.toks.slice(0, eq)).postfix()
    if (new Parser(p.toks.slice(0, eq)).postfixLength() !== eq) throw new NotConverted('this assignment target is not converted')
    const valueToks = p.toks.slice(eq + 1)
    if (!valueToks.length) throw new NotConverted('nothing is assigned')
    const value = this.parseAll(valueToks)
    this.assign(target, value, s, isSet)
  }

  private expressionStatement(toks: Tok[], s: Statement): void {
    // An assignment: the first "=" outside parentheses after a target.
    const p = new Parser(toks)
    const targetLength = p.postfixLength()
    if (targetLength > 0 && toks[targetLength]?.t === 'op' && toks[targetLength].v === '=') {
      this.assignment(new Parser(toks), s, false)
      return
    }
    this.callStatement(new Parser(toks), s)
  }

  private assign(target: Expr, valueExpr: Expr, s: Statement, isSet: boolean): void {
    // Application.ScreenUpdating = False and the like: nothing to do in a script.
    if (target.k === 'member' && isApplication(target.obj) && IGNORED_SETTINGS.has(target.name.toLowerCase())) {
      this.emit(`// Not needed in a script (line ${s.line}): ${oneLine(s.text.trim())}`)
      this.warn(s, 'note', `Application.${target.name} has no meaning in a script; dropped.`)
      return
    }
    if (target.k === 'id') {
      const lower = target.name.toLowerCase()
      const value = isSet ? this.expr(valueExpr) : this.value(valueExpr)
      if (this.proc?.kind === 'function' && lower === this.proc.name.toLowerCase()) {
        this.emit(`${this.proc.js}_result = ${value.code}`, s.comment)
        return
      }
      const known = this.vars.get(lower) ?? this.moduleVars.get(lower)
      if (known && (known.kind === 'range' || known.kind === 'sheet') && !isSet) {
        if (known.kind === 'range') {
          this.emit(`await ${known.js}.setValue(${value.code})`, s.comment)
          return
        }
        throw new NotConverted('assigning to a worksheet is not converted')
      }
      const js = this.variable(target.name, isSet ? (value.kind === 'value' ? 'value' : value.kind) : 'value')
      this.emit(`${js} = ${value.code}`, s.comment)
      return
    }
    if (target.k === 'call' && target.fn.k === 'id') {
      const known = this.vars.get(target.fn.name.toLowerCase()) ?? this.moduleVars.get(target.fn.name.toLowerCase())
      if (known?.kind === 'array') {
        if (target.args.length !== 1 || !target.args[0]) throw new NotConverted('arrays with more than one dimension are not converted')
        this.emit(`${known.js}[${this.value(target.args[0]).code}] = ${this.value(valueExpr).code}`, s.comment)
        return
      }
    }
    // Properties of ranges and sheets.
    const prop = target.k === 'member' ? target.name.toLowerCase() : null
    if (target.k === 'member' && prop) {
      // .Interior.Color, .Font.Bold …
      if (target.obj.k === 'member') {
        const group = target.obj.name.toLowerCase()
        if (group === 'interior' || group === 'font') {
          const range = this.expr(target.obj.obj)
          if (range.kind !== 'range') throw new NotConverted(`${target.obj.name} is converted on ranges only`)
          const v = this.value(valueExpr)
          let format: string
          if (group === 'interior') {
            if (prop !== 'color') throw new NotConverted(`Interior.${target.name} is not converted (Interior.Color is)`)
            format = `{ fill: ${this.colour(v)} }`
          } else if (prop === 'bold' || prop === 'italic' || prop === 'strikethrough') format = `{ ${prop}: ${bool(v)} }`
          else if (prop === 'underline') format = `{ underline: ${bool(v)} }`
          else if (prop === 'color') format = `{ fontColor: ${this.colour(v)} }`
          else if (prop === 'size') format = `{ fontSize: ${v.code} }`
          else if (prop === 'name') format = `{ fontName: ${v.code} }`
          else throw new NotConverted(`Font.${target.name} is not converted`)
          this.emit(`await ${range.code}.setFormat(${format})`, s.comment)
          return
        }
      }
      const obj = this.expr(target.obj)
      const v = this.value(valueExpr)
      if (obj.kind === 'range') {
        switch (prop) {
          case 'value': case 'value2': this.emit(`await ${obj.code}.setValue(${v.code})`, s.comment); return
          case 'formula': this.emit(`await ${obj.code}.setFormula(${v.code})`, s.comment); return
          case 'numberformat': this.emit(`await ${obj.code}.setNumberFormat(${v.code})`, s.comment); return
          case 'horizontalalignment': {
            const raw = valueExpr.k === 'id' ? ALIGN[valueExpr.name.toLowerCase()] : undefined
            if (!raw) throw new NotConverted('only xlLeft, xlCenter, xlRight and xlGeneral are converted')
            this.emit(`await ${obj.code}.setFormat({ horizontalAlignment: ${jsString(raw)} })`, s.comment)
            return
          }
          case 'wraptext': this.emit(`await ${obj.code}.setFormat({ wrapText: ${bool(v)} })`, s.comment); return
          default: throw new NotConverted(`setting .${target.name} is not converted`)
        }
      }
      if (obj.kind === 'sheet' && prop === 'name') {
        this.emit(`await ${obj.code}.setName(${v.code})`, s.comment)
        return
      }
      throw new NotConverted(`setting .${target.name} is not converted`)
    }
    const obj = this.expr(target)
    if (obj.kind === 'range' && !isSet) {
      this.emit(`await ${obj.code}.setValue(${this.value(valueExpr).code})`, s.comment)
      return
    }
    throw new NotConverted('this assignment is not converted')
  }

  private callStatement(p: Parser, s: Statement): void {
    const length = p.postfixLength()
    if (length === 0) throw new NotConverted('the statement could not be read')
    const head = new Parser(p.toks.slice(0, length)).postfix()
    let rest = p.toks.slice(length)
    let args: Array<Expr | null> = []
    let target = head
    if (rest.length) {
      args = splitTokens(rest).map((part) => (part.length ? new Parser(part).argAll() : null))
      rest = []
    } else if (head.k === 'call') {
      // "Foo(1)" or "Call Foo(1, 2)": the parentheses are the argument list.
      target = head.fn
      args = head.args
    }
    // MsgBox "text"
    if (target.k === 'id') {
      const lower = target.name.toLowerCase()
      if (lower === 'msgbox') {
        if (!args[0]) throw new NotConverted('MsgBox without a message')
        this.emit(`console.log(${this.value(args[0]).code})`, s.comment)
        return
      }
      if (lower === 'calculate') {
        this.emit('await workbook.calculate()', s.comment)
        return
      }
      const proc = this.procs.get(lower)
      if (proc) {
        this.emit(`await ${proc.js}(${args.map((a) => (a ? this.value(a).code : 'undefined')).join(', ')})`, s.comment)
        return
      }
      if (this.vars.has(lower) || this.moduleVars.has(lower)) throw new NotConverted('this statement is not converted')
      throw new NotConverted(`${target.name} is not a macro of this module and not converted`)
    }
    if (target.k === 'member') {
      const method = target.name.toLowerCase()
      if (isApplication(target.obj) && method === 'calculate') {
        this.emit('await workbook.calculate()', s.comment)
        return
      }
      if (target.obj.k === 'id' && /^(worksheets|sheets)$/i.test(target.obj.name) && method === 'add') {
        if (args.some(Boolean)) throw new NotConverted('Worksheets.Add with arguments is not converted')
        this.emit('workbook.addWorksheet()', s.comment)
        return
      }
      const obj = this.expr(target.obj)
      const noArgs = () => {
        if (args.some(Boolean)) throw new NotConverted(`.${target.name} with arguments is not converted`)
      }
      if (obj.kind === 'range') {
        switch (method) {
          case 'clearcontents': noArgs(); this.emit(`await ${obj.code}.clear('contents')`, s.comment); return
          case 'clear': noArgs(); this.emit(`await ${obj.code}.clear('all')`, s.comment); return
          case 'clearformats': noArgs(); this.emit(`await ${obj.code}.clear('formats')`, s.comment); return
          case 'select': case 'activate': noArgs(); this.emit(`await ${obj.code}.select()`, s.comment); return
          case 'merge': noArgs(); this.emit(`await ${obj.code}.merge()`, s.comment); return
          case 'unmerge': noArgs(); this.emit(`await ${obj.code}.unmerge()`, s.comment); return
          case 'autofilter': noArgs(); this.emit(`await ${obj.code}.applyFilter()`, s.comment); return
          case 'calculate': noArgs(); this.emit('await workbook.calculate()', s.comment); return
          default: throw new NotConverted(`.${target.name} on a range is not converted`)
        }
      }
      if (obj.kind === 'sheet') {
        switch (method) {
          case 'activate': case 'select': noArgs(); this.emit(`await ${obj.code}.activate()`, s.comment); return
          case 'delete': noArgs(); this.emit(`await ${obj.code}.delete()`, s.comment); return
          case 'calculate': noArgs(); this.emit('await workbook.calculate()', s.comment); return
          default: throw new NotConverted(`.${target.name} on a worksheet is not converted`)
        }
      }
      if (obj.kind === 'workbook' && method === 'calculate') {
        this.emit('await workbook.calculate()', s.comment)
        return
      }
    }
    throw new NotConverted('this statement is not converted')
  }

  // ---- expressions

  private parseAll(toks: Tok[]): Expr {
    const p = new Parser(toks)
    const e = p.expr()
    if (!p.done()) throw new ParseError(`unexpected ${p.peek()!.v}`)
    return e
  }

  private condition(toks: Tok[]): string {
    if (!toks.length) throw new NotConverted('missing condition')
    return this.value(this.parseAll(toks)).code
  }

  /** A variable for assignment (declared implicitly when new). */
  private variable(name: string, kind: Kind): string {
    const lower = name.toLowerCase()
    const known = this.vars.get(lower) ?? this.moduleVars.get(lower)
    if (known) {
      if (known.kind === 'value' && kind !== 'value') known.kind = kind
      return known.js
    }
    const js = safeName(name)
    this.vars.set(lower, { js, kind })
    this.implicit.set(lower, js)
    return js
  }

  private expr(source: Expr | Parser): Code {
    if (!(source instanceof Parser)) return this.gen(source)
    const e = source.expr()
    if (!source.done()) throw new ParseError(`unexpected ${source.peek()!.v}`)
    return this.gen(e)
  }

  /** An expression used as a value (a Range gives its value, as VBA's default property). */
  private value(e: Expr): Code {
    const c = this.gen(e)
    if (c.kind === 'range') return { code: `(await ${c.code}.getValue())`, kind: 'value' }
    if (c.kind !== 'value') throw new NotConverted('a worksheet or workbook is used as a value')
    return c
  }

  private colour(v: Code): string {
    if (v.literal === 'num') {
      const n = Number(v.code)
      return jsString(`#${[n & 255, (n >> 8) & 255, (n >> 16) & 255].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase()}`)
    }
    this.helpers.add('vbaColor')
    return `vbaColor(${v.code})`
  }

  private gen(e: Expr): Code {
    switch (e.k) {
      case 'num': return { code: jsNumber(e.v), kind: 'value', simple: true, literal: 'num' }
      case 'str': return { code: jsString(e.v), kind: 'value', simple: true, literal: 'str' }
      case 'bool': return { code: String(e.v), kind: 'value', simple: true }
      case 'nothing': return { code: 'null', kind: 'value', simple: true }
      case 'paren': {
        const inner = this.gen(e.e)
        return inner.kind === 'value' && !inner.simple ? { code: `(${inner.code})`, kind: 'value', simple: true } : inner
      }
      case 'named': throw new NotConverted(`named arguments (${e.name}:=) are not converted`)
      case 'with': {
        const v = this.withs[this.withs.length - 1]
        if (!v) throw new NotConverted('a leading "." outside With')
        return { code: v, kind: this.withKinds[this.withKinds.length - 1] ?? 'range', simple: true }
      }
      case 'un': {
        const inner = this.value(e.e)
        if (e.op === 'not') return { code: `!${wrap(inner)}`, kind: 'value' }
        if (e.op === '-' && inner.literal === 'num') return { code: jsNumber(-Number(inner.code)), kind: 'value', simple: true, literal: 'num' }
        return { code: `${e.op}${wrap(inner)}`, kind: 'value' }
      }
      case 'bin': return this.binary(e)
      case 'id': return this.identifier(e.name)
      case 'member': return this.member(e)
      case 'call': return this.call(e)
    }
  }

  private binary(e: Extract<Expr, { k: 'bin' }>): Code {
    if (e.op === 'is') {
      const l = this.gen(e.l)
      const r = this.gen(e.r)
      return { code: `${wrap(l)} ${r.code === 'null' ? '==' : '==='} ${wrap(r)}`, kind: 'value' }
    }
    if (e.op === 'like') throw new NotConverted('Like is not converted')
    if (e.op === 'imp' || e.op === 'eqv') throw new NotConverted(`${e.op === 'imp' ? 'Imp' : 'Eqv'} is not converted`)
    const l = this.value(e.l)
    const r = this.value(e.r)
    const map: Record<string, string> = { '=': '==', '<>': '!=', and: '&&', andalso: '&&', or: '||', orelse: '||', mod: '%', '^': '**' }
    if (e.op === '&') {
      const part = (c: Code) => (c.literal === 'str' || c.text ? c.code : `String(${c.code} ?? '')`)
      return { code: `${part(l)} + ${part(r)}`, kind: 'value', text: true }
    }
    if (e.op === '\\') return { code: `Math.trunc(${wrap(l)} / ${wrap(r)})`, kind: 'value', simple: true }
    if (e.op === 'xor') return { code: `(Boolean(${l.code}) !== Boolean(${r.code}))`, kind: 'value', simple: true }
    const op = map[e.op] ?? e.op
    return { code: `${wrap(l)} ${op} ${wrap(r)}`, kind: 'value' }
  }

  private activeSheet(): string {
    return 'workbook.getActiveWorksheet()'
  }

  private identifier(name: string): Code {
    const lower = name.toLowerCase()
    const known = this.vars.get(lower) ?? this.moduleVars.get(lower)
    if (known) return { code: known.js, kind: known.kind === 'array' ? 'value' : known.kind, simple: true }
    switch (lower) {
      case 'activesheet': return { code: this.activeSheet(), kind: 'sheet', simple: true }
      case 'activeworkbook': case 'thisworkbook': return { code: 'workbook', kind: 'workbook', simple: true }
      case 'activecell': return { code: 'workbook.getActiveCell()', kind: 'range', simple: true }
      case 'selection': return { code: 'workbook.getSelectedRange()', kind: 'range', simple: true }
      case 'worksheets': case 'sheets': return { code: 'workbook', kind: 'sheets', simple: true }
      case 'application': return { code: 'Application', kind: 'app', simple: true }
      case 'now': return { code: 'new Date()', kind: 'value', simple: true }
      case 'date': return { code: 'new Date()', kind: 'value', simple: true }
      case 'rows': case 'columns': return { code: lower, kind: 'app', simple: true }
    }
    if (lower in COLOURS) return { code: jsNumber(COLOURS[lower]), kind: 'value', simple: true, literal: 'num' }
    if (lower in CONSTANTS) {
      const code = CONSTANTS[lower]
      return { code, kind: 'value', simple: true, ...(code.startsWith('"') ? { literal: 'str' as const } : /^-?\d+$/.test(code) ? { literal: 'num' as const } : {}) }
    }
    const proc = this.procs.get(lower)
    if (proc) {
      if (proc.kind !== 'function') throw new NotConverted(`${proc.name} is a Sub, used as a value`)
      return { code: `(await ${proc.js}())`, kind: 'value', simple: true }
    }
    if (/^(xl|vb|mso)[A-Z]/.test(name)) throw new NotConverted(`the constant ${name} is not converted`)
    // A variable VBA declares on first use.
    return { code: this.variable(name, 'value'), kind: 'value', simple: true }
  }

  private sheetBase(obj: Expr | null): Code {
    if (!obj) return { code: this.activeSheet(), kind: 'sheet', simple: true }
    const base = this.gen(obj)
    if (base.kind === 'sheet' || base.kind === 'range') return base
    throw new NotConverted('Range and Cells are converted on worksheets and ranges')
  }

  /** Range(…) and Cells(…) on a sheet (or on a range: relative to it). */
  private rangeCall(obj: Expr | null, name: string, args: Array<Expr | null>): Code {
    const base = this.sheetBase(obj)
    const lower = name.toLowerCase()
    if (lower === 'range') {
      if (args.length !== 1 || !args[0]) throw new NotConverted('Range with two corners is not converted; use Range("A1:B2")')
      const address = this.value(args[0])
      if (base.kind === 'range') throw new NotConverted('Range(…) inside a range is not converted')
      return { code: `${base.code}.getRange(${address.code})`, kind: 'range', simple: true }
    }
    if (args.length === 0) {
      if (base.kind === 'sheet') return { code: `${base.code}.getRange()`, kind: 'range', simple: true }
      return base
    }
    if (args.length !== 2 || !args[0] || !args[1]) throw new NotConverted('Cells(row, column) needs both arguments')
    // Cells(Rows.Count, c).End(xlUp) is handled by member(); here the plain cell.
    const row = this.index(args[0])
    const column = args[1].k === 'str' ? jsNumber(columnIndex(args[1].v)) : this.index(args[1])
    return { code: `${base.code}.getCell(${row}, ${column})`, kind: 'range', simple: true }
  }

  /** A 1-based VBA index as a 0-based one. */
  private index(e: Expr): string {
    if (e.k === 'member' && e.obj.k === 'id' && /^(rows|columns)$/i.test(e.obj.name) && e.name.toLowerCase() === 'count') return e.obj.name.toLowerCase() === 'rows' ? '1048575' : '16383'
    const c = this.value(e)
    if (c.literal === 'num') return jsNumber(Number(c.code) - 1)
    return `${wrap(c)} - 1`
  }

  private member(e: Extract<Expr, { k: 'member' }>): Code {
    const name = e.name.toLowerCase()
    // Rows.Count, Columns.Count
    if (e.obj.k === 'id' && /^(rows|columns)$/i.test(e.obj.name) && !this.isLocalName(e.obj.name.toLowerCase()) && name === 'count') return { code: e.obj.name.toLowerCase() === 'rows' ? '1048576' : '16384', kind: 'value', simple: true, literal: 'num' }
    if (e.obj.k === 'id' && e.obj.name.toLowerCase() === 'application' && name === 'worksheetfunction') return { code: 'WorksheetFunction', kind: 'app', simple: true }
    if (e.obj.k === 'id' && e.obj.name.toLowerCase() === 'worksheetfunction' && !this.isLocalName('worksheetfunction')) throw new NotConverted('WorksheetFunction.' + e.name + ' needs arguments')
    if (e.obj.k === 'member' && e.obj.name.toLowerCase() === 'font') {
      const range = this.gen(e.obj.obj)
      if (range.kind !== 'range') throw new NotConverted('Font is converted on ranges only')
      const map: Record<string, string> = { bold: 'bold', italic: 'italic', underline: 'underline', size: 'fontSize', name: 'fontName' }
      if (!map[name]) throw new NotConverted(`reading Font.${e.name} is not converted`)
      return { code: `(await ${range.code}.getFormat()).${map[name]}`, kind: 'value', simple: true }
    }
    if (e.obj.k === 'member' && /^(rows|columns)$/i.test(e.obj.name) && name === 'count') {
      const range = this.gen(e.obj.obj)
      if (range.kind !== 'range') throw new NotConverted(`.${e.obj.name}.Count is converted on ranges only`)
      return { code: `(await ${range.code}.get${e.obj.name.toLowerCase() === 'rows' ? 'Row' : 'Column'}Count())`, kind: 'value', simple: true }
    }
    if (name === 'range' || name === 'cells') return this.rangeCall(e.obj, e.name, [])
    const obj = this.gen(e.obj)
    switch (obj.kind) {
      case 'range':
        switch (name) {
          case 'value': case 'value2': return { code: `(await ${obj.code}.getValue())`, kind: 'value', simple: true }
          case 'formula': return { code: `(await ${obj.code}.getFormula())`, kind: 'value', simple: true }
          case 'text': return { code: `(await ${obj.code}.getText())`, kind: 'value', simple: true }
          case 'numberformat': return { code: `(await ${obj.code}.getNumberFormats())[0][0]`, kind: 'value', simple: true }
          case 'row': return { code: `((await ${obj.code}.getRowIndex()) + 1)`, kind: 'value', simple: true }
          case 'column': return { code: `((await ${obj.code}.getColumnIndex()) + 1)`, kind: 'value', simple: true }
          case 'count': return { code: `((await ${obj.code}.getRowCount()) * (await ${obj.code}.getColumnCount()))`, kind: 'value', simple: true }
          case 'address': return { code: `(await ${obj.code}.getAddress())`, kind: 'value', simple: true }
          case 'entirerow': return { code: `${obj.code}.getEntireRow()`, kind: 'range', simple: true }
          case 'entirecolumn': return { code: `${obj.code}.getEntireColumn()`, kind: 'range', simple: true }
        }
        throw new NotConverted(`.${e.name} of a range is not converted`)
      case 'sheet':
        if (name === 'name') return { code: `(await ${obj.code}.getName())`, kind: 'value', simple: true }
        if (name === 'usedrange') return { code: `${obj.code}.getUsedRange()`, kind: 'range', simple: true }
        throw new NotConverted(`.${e.name} of a worksheet is not converted`)
      case 'workbook':
        if (name === 'worksheets' || name === 'sheets') return { code: 'workbook', kind: 'sheets', simple: true }
        if (name === 'activesheet') return { code: this.activeSheet(), kind: 'sheet', simple: true }
        if (name === 'name') return { code: '(await workbook.getName())', kind: 'value', simple: true }
        throw new NotConverted(`.${e.name} of a workbook is not converted`)
      case 'sheets':
        if (name === 'count') return { code: '(await workbook.getWorksheets()).length', kind: 'value', simple: true }
        throw new NotConverted(`.${e.name} of the worksheets is not converted`)
      case 'app':
        if (obj.code === 'Application') {
          if (name === 'activesheet') return { code: this.activeSheet(), kind: 'sheet', simple: true }
          if (name === 'activecell') return { code: 'workbook.getActiveCell()', kind: 'range', simple: true }
          if (name === 'activeworkbook' || name === 'thisworkbook') return { code: 'workbook', kind: 'workbook', simple: true }
          if (name === 'selection') return { code: 'workbook.getSelectedRange()', kind: 'range', simple: true }
        }
        throw new NotConverted(`${e.name} is not converted`)
      default:
        throw new NotConverted(`.${e.name} is not converted`)
    }
  }

  private call(e: Extract<Expr, { k: 'call' }>): Code {
    const fn = e.fn
    if (fn.k === 'member') {
      const name = fn.name.toLowerCase()
      if (name === 'range' || name === 'cells') return this.rangeCall(fn.obj, fn.name, e.args)
      // WorksheetFunction.Sum(…)
      if ((fn.obj.k === 'id' && fn.obj.name.toLowerCase() === 'worksheetfunction' && !this.isLocalName('worksheetfunction')) || (fn.obj.k === 'member' && fn.obj.name.toLowerCase() === 'worksheetfunction' && isApplication(fn.obj.obj))) {
        if (!['sum', 'max', 'min', 'average', 'count'].includes(name)) throw new NotConverted(`WorksheetFunction.${fn.name} is not converted`)
        this.helpers.add('vbaWorksheetFunction')
        const args = e.args.map((a) => {
          if (!a) throw new NotConverted('empty argument')
          const c = this.gen(a)
          if (c.kind === 'range') return `(await ${c.code}.getValues())`
          if (c.kind !== 'value') throw new NotConverted('a worksheet is not a number')
          return c.code
        })
        return { code: `vbaWorksheetFunction(${jsString(name)}, ${args.join(', ')})`, kind: 'value', simple: true }
      }
      if (/^(worksheets|sheets)$/.test(name)) {
        const base = this.gen(fn.obj)
        if (base.kind !== 'workbook') throw new NotConverted(`.${fn.name}(…) is converted on the workbook only`)
        return this.sheetByArg(e.args)
      }
      if (name === 'end') {
        // Cells(Rows.Count, c).End(xlUp): the last filled cell of the column.
        const cells = fn.obj
        const up = e.args.length === 1 && e.args[0]?.k === 'id' && e.args[0].name.toLowerCase() === 'xlup'
        if (up && cells.k === 'call' && (cells.fn.k === 'id' || (cells.fn.k === 'member' && cells.fn.name.toLowerCase() === 'cells')) && (cells.fn.k !== 'id' || cells.fn.name.toLowerCase() === 'cells') && cells.args.length === 2 && cells.args[0] && cells.args[1]) {
          const first = cells.args[0]
          const isRowsCount = (first.k === 'member' && first.obj.k === 'id' && first.obj.name.toLowerCase() === 'rows' && first.name.toLowerCase() === 'count') || (first.k === 'num' && first.v >= 65536)
          if (isRowsCount) {
            const base = this.sheetBase(cells.fn.k === 'member' ? cells.fn.obj : null)
            if (base.kind !== 'sheet') throw new NotConverted('.End(xlUp) is converted on worksheet cells only')
            const column = cells.args[1].k === 'str' ? jsNumber(columnIndex(cells.args[1].v)) : this.index(cells.args[1])
            this.helpers.add('vbaLastRow')
            return { code: `${base.code}.getCell((await vbaLastRow(${base.code}, ${column})) - 1, ${column})`, kind: 'range', simple: true }
          }
        }
        throw new NotConverted('.End is converted only as Cells(Rows.Count, column).End(xlUp)')
      }
      const obj = this.gen(fn.obj)
      if (obj.kind === 'range') {
        const args = e.args
        switch (name) {
          case 'offset': {
            const [r, c] = [args[0] ? this.value(args[0]).code : '0', args[1] ? this.value(args[1]).code : '0']
            return { code: `${obj.code}.getOffsetRange(${r}, ${c})`, kind: 'range', simple: true }
          }
          case 'resize': {
            this.helpers.add('vbaResize')
            const r = args[0] ? this.value(args[0]).code : 'undefined'
            const c = args[1] ? this.value(args[1]).code : 'undefined'
            return { code: `(await vbaResize(${obj.code}, ${r}, ${c}))`, kind: 'range', simple: true }
          }
          case 'cells': return this.rangeCall(fn.obj, 'cells', args)
          case 'value': return this.gen({ k: 'member', obj: fn.obj, name: fn.name })
        }
        throw new NotConverted(`.${fn.name}(…) of a range is not converted`)
      }
      if (obj.kind === 'app' && obj.code === 'WorksheetFunction') return this.call({ k: 'call', fn: { k: 'member', obj: { k: 'id', name: 'WorksheetFunction' }, name: fn.name }, args: e.args })
      throw new NotConverted(`.${fn.name}(…) is not converted`)
    }
    if (fn.k !== 'id') throw new NotConverted('this call is not converted')
    const lower = fn.name.toLowerCase()
    const known = this.vars.get(lower) ?? this.moduleVars.get(lower)
    if (known?.kind === 'array') {
      if (e.args.length !== 1 || !e.args[0]) throw new NotConverted('arrays with more than one dimension are not converted')
      return { code: `${known.js}[${this.value(e.args[0]).code}]`, kind: 'value', simple: true }
    }
    if (lower === 'range' || lower === 'cells') return this.rangeCall(null, fn.name, e.args)
    if (lower === 'worksheets' || lower === 'sheets') return this.sheetByArg(e.args)
    const proc = this.procs.get(lower)
    if (proc) {
      if (proc.kind !== 'function') throw new NotConverted(`${proc.name} is a Sub, used as a value`)
      return { code: `(await ${proc.js}(${e.args.map((a) => (a ? this.value(a).code : 'undefined')).join(', ')}))`, kind: 'value', simple: true }
    }
    return this.builtin(fn.name, e.args)
  }

  private sheetByArg(args: Array<Expr | null>): Code {
    if (args.length !== 1 || !args[0]) throw new NotConverted('Worksheets(…) needs one name or number')
    const arg = this.value(args[0])
    if (arg.literal === 'num') return { code: `(await workbook.getWorksheets())[${jsNumber(Number(arg.code) - 1)}]`, kind: 'sheet', simple: true }
    if (arg.literal === 'str') return { code: `workbook.getWorksheet(${arg.code})`, kind: 'sheet', simple: true }
    return { code: `workbook.getWorksheet(String(${arg.code}))`, kind: 'sheet', simple: true }
  }

  private builtin(name: string, rawArgs: Array<Expr | null>): Code {
    const lower = name.toLowerCase().replace(/\$$/, '')
    const args = rawArgs.map((a) => (a ? this.value(a) : null))
    const need = (n: number, max = n) => {
      if (args.length < n || args.length > max || args.slice(0, n).some((a) => !a)) throw new NotConverted(`${name} needs ${n === max ? n : `${n} to ${max}`} argument${max === 1 ? '' : 's'}`)
    }
    const a = (i: number) => args[i]!.code
    const s = (i: number) => (args[i]!.literal === 'str' || args[i]!.text ? a(i) : `String(${a(i)} ?? '')`)
    const v = (code: string): Code => ({ code, kind: 'value', simple: true })
    const t = (code: string): Code => ({ code, kind: 'value', simple: true, text: true })
    switch (lower) {
      case 'msgbox':
        need(1, 3)
        if (args.length > 1) throw new NotConverted('MsgBox with buttons waits for an answer; scripts cannot ask')
        return v(`(console.log(${a(0)}), 1)`)
      case 'left': need(2); return t(`${s(0)}.slice(0, ${a(1)})`)
      case 'right': need(2); this.helpers.add('vbaRight'); return t(`vbaRight(${a(0)}, ${a(1)})`)
      case 'mid': need(2, 3); return t(`${s(0)}.substr(${args[1]!.literal === 'num' ? jsNumber(Number(a(1)) - 1) : `${wrap(args[1]!)} - 1`}${args[2] ? `, ${a(2)}` : ''})`)
      case 'len': need(1); return v(`${s(0)}.length`)
      case 'ucase': need(1); return t(`${s(0)}.toUpperCase()`)
      case 'lcase': need(1); return t(`${s(0)}.toLowerCase()`)
      case 'trim': need(1); return t(`${s(0)}.trim()`)
      case 'ltrim': need(1); return t(`${s(0)}.trimStart()`)
      case 'rtrim': need(1); return t(`${s(0)}.trimEnd()`)
      case 'instr':
        need(2, 2)
        return v(`(${s(0)}.indexOf(${a(1)}) + 1)`)
      case 'replace': need(3); return t(`${s(0)}.split(${a(1)}).join(${a(2)})`)
      case 'strreverse': need(1); return t(`[...${s(0)}].reverse().join('')`)
      case 'space': need(1); return t(`' '.repeat(${a(0)})`)
      case 'chr': need(1); return t(`String.fromCharCode(${a(0)})`)
      case 'asc': need(1); return v(`${s(0)}.charCodeAt(0)`)
      case 'cstr': need(1); return t(s(0))
      case 'cdbl': case 'csng': case 'ccur': case 'cdec': case 'val': need(1); return v(`Number(${a(0)})`)
      case 'cint': case 'clng': case 'clnglng': case 'cbyte': need(1); return v(`Math.round(Number(${a(0)}))`)
      case 'cbool': need(1); return v(`Boolean(${a(0)})`)
      case 'int': need(1); return v(`Math.floor(${a(0)})`)
      case 'fix': need(1); return v(`Math.trunc(${a(0)})`)
      case 'abs': need(1); return v(`Math.abs(${a(0)})`)
      case 'sqr': need(1); return v(`Math.sqrt(${a(0)})`)
      case 'sgn': need(1); return v(`Math.sign(${a(0)})`)
      case 'exp': need(1); return v(`Math.exp(${a(0)})`)
      case 'log': need(1); return v(`Math.log(${a(0)})`)
      case 'sin': case 'cos': case 'tan': need(1); return v(`Math.${lower}(${a(0)})`)
      case 'atn': need(1); return v(`Math.atan(${a(0)})`)
      case 'rnd': return v('Math.random()')
      case 'round': need(1, 2); this.helpers.add('vbaRound'); return v(`vbaRound(${a(0)}${args[1] ? `, ${a(1)}` : ''})`)
      case 'isempty': need(1); return v(`(${a(0)} == null || ${a(0)} === '')`)
      case 'isnumeric': need(1); return v(`(${a(0)} !== '' && ${a(0)} !== null && !isNaN(Number(${a(0)})))`)
      case 'isnull': need(1); return v(`(${a(0)} == null)`)
      case 'rgb': {
        need(3)
        if (args.every((x) => x!.literal === 'num')) return { code: jsNumber(Number(a(0)) + Number(a(1)) * 256 + Number(a(2)) * 65536), kind: 'value', simple: true, literal: 'num' }
        return v(`(${a(0)} + ${wrap(args[1]!)} * 256 + ${wrap(args[2]!)} * 65536)`)
      }
      case 'ubound': need(1); return v(`(${a(0)}.length - 1)`)
      case 'lbound': need(1); return v('0')
      case 'iif': need(3); return v(`(${a(0)} ? ${a(1)} : ${a(2)})`)
      case 'now': case 'date': return v('new Date()')
      case 'year': need(1); return v(`new Date(${a(0)}).getFullYear()`)
      case 'month': need(1); return v(`(new Date(${a(0)}).getMonth() + 1)`)
      case 'day': need(1); return v(`new Date(${a(0)}).getDate()`)
      case 'array': return v(`[${args.map((x) => x?.code ?? 'undefined').join(', ')}]`)
      case 'split': need(1, 2); return v(`${s(0)}.split(${args[1] ? a(1) : jsString(' ')})`)
      case 'join': need(1, 2); return v(`${a(0)}.join(${args[1] ? a(1) : jsString(' ')})`)
      case 'format': throw new NotConverted('Format is not converted: use a number format on the cell')
    }
    throw new NotConverted(`${name} is not converted`)
  }

  private helperCode(): string[] {
    const out: string[] = []
    if (this.helpers.has('notConverted')) out.push(`function notConverted(line) {\n  throw new Error(${jsString(`Line `)} + line + ${jsString(` of the VBA module "${oneLine(this.moduleName)}" was not converted.`)})\n}`)
    if (this.helpers.has('vbaColor')) out.push("/** A VBA colour number (blue * 65536 + green * 256 + red) as #RRGGBB. */\nfunction vbaColor(n) {\n  n = Number(n) || 0\n  return '#' + [n & 255, (n >> 8) & 255, (n >> 16) & 255].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase()\n}")
    if (this.helpers.has('vbaResize')) out.push('/** Range.Resize: rows and columns from the top-left cell (an omitted size keeps the range\'s own). */\nasync function vbaResize(range, rows, columns) {\n  const r = rows ?? await range.getRowCount()\n  const c = columns ?? await range.getColumnCount()\n  return range.getCell(0, 0).getResizedRange(r - 1, c - 1)\n}')
    if (this.helpers.has('vbaRight')) out.push("function vbaRight(text, n) {\n  const s = String(text ?? '')\n  return s.slice(Math.max(0, s.length - n))\n}")
    if (this.helpers.has('vbaRound')) out.push('/** VBA rounds halves to even. */\nfunction vbaRound(x, digits = 0) {\n  const f = 10 ** digits\n  const y = x * f\n  const r = Math.round(y)\n  return (Math.abs(y % 1) === 0.5 && r % 2 !== 0 ? r - 1 : r) / f\n}')
    if (this.helpers.has('vbaLastRow')) out.push("/** Cells(Rows.Count, column).End(xlUp).Row: the last row with something in the column (1 when it is empty). */\nasync function vbaLastRow(sheet, column) {\n  const used = sheet.getUsedRange(true)\n  const top = await used.getRowIndex()\n  const left = await used.getColumnIndex()\n  const values = await used.getValues()\n  for (let i = values.length - 1; i >= 0; i--) {\n    const v = values[i][column - left]\n    if (v !== undefined && v !== null && v !== '') return top + i + 1\n  }\n  return 1\n}")
    if (this.helpers.has('vbaWorksheetFunction')) out.push("/** WorksheetFunction.Sum/Max/Min/Average/Count over numbers and range values. */\nfunction vbaWorksheetFunction(name, ...args) {\n  const numbers = args.flat(2).filter((v) => typeof v === 'number')\n  if (name === 'count') return numbers.length\n  if (name === 'sum') return numbers.reduce((a, b) => a + b, 0)\n  if (name === 'average') return numbers.reduce((a, b) => a + b, 0) / numbers.length\n  if (!numbers.length) return 0\n  return name === 'max' ? Math.max(...numbers) : Math.min(...numbers)\n}")
    return out
  }
}

// ------------------------------------------------------------------ small helpers

function tokensOrThrow(text: string): Tok[] {
  const toks = tokenize(text)
  if (!toks) throw new NotConverted('the line could not be read')
  return toks
}

function reasonOf(error: unknown): string {
  if (error instanceof NotConverted) return capitalise(error.message)
  if (error instanceof ParseError) return `Not understood (${error.message}).`
  return error instanceof Error ? error.message : String(error)
}

const capitalise = (text: string) => (text ? `${text[0].toUpperCase()}${text.slice(1)}${/[.!?)]$/.test(text) ? '' : '.'}` : 'Not converted.')

const wrap = (c: Code) => (c.simple ? c.code : `(${c.code})`)
const bool = (c: Code) => (c.code === 'true' || c.code === 'false' ? c.code : `Boolean(${c.code})`)

const isApplication = (e: Expr) => e.k === 'id' && e.name.toLowerCase() === 'application'

function kindOfType(type: string | undefined): Kind | null {
  switch ((type ?? '').toLowerCase()) {
    case 'range': case 'excel.range': return 'range'
    case 'worksheet': case 'excel.worksheet': return 'sheet'
    case 'workbook': case 'excel.workbook': return 'workbook'
    case '': case 'variant': case 'object': return null
    default: return 'value'
  }
}

function initialValue(type: string): string {
  switch (type) {
    case 'string': return "''"
    case 'boolean': return 'false'
    case 'integer': case 'long': case 'longlong': case 'double': case 'single': case 'currency': case 'byte': case 'decimal': return '0'
    case 'date': return 'null'
    default: return 'undefined'
  }
}

function columnIndex(letters: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) throw new NotConverted(`"${oneLine(letters)}" is not a column`)
  return [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
}

/** Splits a line at ":" separators outside strings (":=" kept). */
function splitStatements(code: string): string[] {
  const out: string[] = []
  let current = ''
  let inString = false
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === '"') inString = !inString
    if (!inString && ch === ':' && code[i + 1] !== '=') {
      out.push(current.trim())
      current = ''
      continue
    }
    current += ch
  }
  out.push(current.trim())
  return out.filter((part, i) => part || i < out.length - 1).filter(Boolean)
}

/** A one-line If's Then part and Else part (null when there is none). */
function splitElse(code: string): [string, string | null] {
  let inString = false
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === '"') inString = !inString
    if (!inString && /^else\b/i.test(code.slice(i)) && (i === 0 || /[\s:]/.test(code[i - 1]))) return [code.slice(0, i), code.slice(i + 4)]
  }
  return [code, null]
}

/** Splits declarations at top-level commas. */
function splitTopLevel(text: string): string[] {
  const out: string[] = []
  let depth = 0
  let inString = false
  let current = ''
  for (const ch of text) {
    if (ch === '"') inString = !inString
    if (!inString) {
      if (ch === '(') depth++
      if (ch === ')') depth--
      if (ch === ',' && depth === 0) {
        out.push(current)
        current = ''
        continue
      }
    }
    current += ch
  }
  out.push(current)
  return out.map((p) => p.trim()).filter(Boolean)
}

/** Index of the first `op` token outside parentheses, or -1. */
function topLevelIndex(toks: Tok[], op: string): number {
  let depth = 0
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.t !== 'op') continue
    if (t.v === '(') depth++
    else if (t.v === ')') depth--
    else if (t.v === op && depth === 0) return i
  }
  return -1
}

/** Splits tokens at top-level separators. */
function splitTokens(toks: Tok[], separators = [',']): Tok[][] {
  const out: Tok[][] = [[]]
  let depth = 0
  for (const t of toks) {
    if (t.t === 'op' && t.v === '(') depth++
    if (t.t === 'op' && t.v === ')') depth--
    if (t.t === 'op' && separators.includes(t.v) && depth === 0) {
      out.push([])
      continue
    }
    out[out.length - 1].push(t)
  }
  return out
}

/** Converts every module of a project (document modules with no code are left out). */
export function convertProject(modules: Array<{ name: string; source: string }>): ConvertedModule[] {
  return modules
    .filter((m) => m.source.split('\n').some((line) => line.trim() && !/^(attribute|option)\s/i.test(line.trim())))
    .map((m) => convertModule(m))
}
