import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import ExcelJS from 'exceljs'
import { parseRange, rangeName } from './a1'

/**
 * Excel (.xlsx) import and export.
 *
 * Round-trips: values, formulas (with Excel's last-calculated result), dynamic-array
 * formulas with their spill ranges, LET/LAMBDA parameter names, fonts, fills, borders,
 * alignment, number formats, merged cells, column widths, row heights, hidden
 * rows/columns/sheets, frozen panes, tab colours.
 * Not yet carried over: charts, pivot tables, images, comments, conditional
 * formatting, data validation.
 */

// ---------------------------------------------------------------------------
// Shared conversion tables
// ---------------------------------------------------------------------------

const H_ALIGN_IN: Record<string, number> = { left: 1, center: 2, right: 3, justify: 4, distributed: 6 }
const H_ALIGN_OUT: Record<number, ExcelJS.Alignment['horizontal']> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'justify', 6: 'distributed' }
const V_ALIGN_IN: Record<string, number> = { top: 1, middle: 2, bottom: 3 }
const V_ALIGN_OUT: Record<number, ExcelJS.Alignment['vertical']> = { 1: 'top', 2: 'middle', 3: 'bottom' }

const BORDER_IN: Record<string, number> = {
  thin: 1, hair: 2, dotted: 3, dashed: 4, dashDot: 5, dashDotDot: 6, double: 7,
  medium: 8, mediumDashed: 9, mediumDashDot: 10, mediumDashDotDot: 11, slantDashDot: 12, thick: 13,
}
const BORDER_OUT: Record<number, ExcelJS.BorderStyle> = Object.fromEntries(
  Object.entries(BORDER_IN).map(([name, id]) => [id, name as ExcelJS.BorderStyle]),
)
const BORDER_SIDES = [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const

/** Default Office theme palette, used when a file colours by theme slot instead of RGB. */
const THEME_COLORS = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72']

const EXCEL_DEFAULT_FONTS = new Set(['Calibri', 'Aptos Narrow'])

const PX_PER_CHAR = 7
const COLUMN_PADDING_PX = 5
const PX_PER_POINT = 4 / 3
const DEFAULT_ROW_HEIGHT_PX = 24
const EXCEL_EPOCH_OFFSET_DAYS = 25569 // days between 1899-12-30 and 1970-01-01
const MS_PER_DAY = 86_400_000

/**
 * Functions newer than Excel 2007 are stored in files with a prefix.
 * Without it Excel shows #NAME? until the cell is re-entered.
 */
const XLFN_FUNCTIONS = new Set(
  `ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND
  BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV
  CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P
  COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT
  F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
  FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK
  HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED
  ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST
  NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
  PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY
  RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY
  STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT
  TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WORKDAY.INTL
  WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`.split(/\s+/),
)
/** Dynamic-array functions that additionally carry the worksheet-function prefix. */
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT'])

/**
 * Functions whose result is normally an array. A formula using one is written as a
 * dynamic-array formula even when it currently fills a single cell, so that Excel
 * spills it when the data grows.
 */
const SPILLING_FUNCTIONS = new Set(
  `ANCHORARRAY BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER GROUPBY HSTACK MAKEARRAY MAP PIVOTBY RANDARRAY SCAN
  SEQUENCE SORT SORTBY TAKE TEXTSPLIT TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS`.split(/\s+/),
)

// ---------------------------------------------------------------------------
// Formula text: typed form <-> stored form
// ---------------------------------------------------------------------------

type TokenKind = 'name' | 'literal' | 'open' | 'close' | 'comma' | 'space' | 'other'
interface Token { text: string; kind: TokenKind }

/**
 * Splits a formula (without its leading =) into tokens. Coarse on purpose: it only has
 * to tell names from everything a name must not be confused with (text in quotes, quoted
 * sheet names, numbers such as 1E5, structured references in brackets).
 */
function tokenize(formula: string): Token[] {
  const tokens: Token[] = []
  const pattern = /"(?:[^"]|"")*"?|'(?:[^']|'')*'?|\[[^\]]*\]?|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|[A-Za-z_\\][A-Za-z0-9_.\\?]*|\s+|[\s\S]/g
  for (const [text] of formula.matchAll(pattern)) {
    const first = text[0]
    let kind: TokenKind = 'other'
    if (first === '"' || first === "'" || first === '[' || (first >= '0' && first <= '9')) kind = 'literal'
    else if (/^[A-Za-z_\\]/.test(text)) kind = 'name'
    else if (text === '(') kind = 'open'
    else if (text === ')') kind = 'close'
    else if (text === ',') kind = 'comma'
    else if (/^\s+$/.test(text)) kind = 'space'
    tokens.push({ text, kind })
  }
  return tokens
}

/** Token ranges in which a set of LET or LAMBDA parameter names is in scope. */
interface NameScope { start: number; end: number; names: Set<string> }

/**
 * Finds every LET and LAMBDA call and the names it defines: in LET the 1st, 3rd, ...
 * arguments except the last; in LAMBDA every argument except the last. An argument
 * only counts when it is a single bare name.
 */
function parameterScopes(tokens: Token[]): NameScope[] {
  const scopes: NameScope[] = []
  const stack: Array<{ fn: string | null; open: number; argStarts: number[]; braces: number }> = []
  tokens.forEach((token, i) => {
    const top = stack[stack.length - 1]
    if (token.kind === 'open') {
      const previous = tokens[i - 1]
      stack.push({ fn: previous?.kind === 'name' ? previous.text.toUpperCase() : null, open: i, argStarts: [i + 1], braces: 0 })
    } else if (top && token.text === '{') top.braces++
    else if (top && token.text === '}') top.braces--
    // A comma inside an array constant separates its values, not the call's arguments.
    else if (top && token.kind === 'comma' && top.braces === 0) top.argStarts.push(i + 1)
    else if (top && token.kind === 'close') {
      stack.pop()
      if (top.fn !== 'LET' && top.fn !== 'LAMBDA') return
      const bounds = [...top.argStarts, i + 1]
      const names = new Set<string>()
      for (let arg = 0; arg < top.argStarts.length - 1; arg++) {
        if (top.fn === 'LET' && arg % 2 === 1) continue
        const inside = tokens.slice(bounds[arg], bounds[arg + 1] - 1).filter((t) => t.kind !== 'space')
        if (inside.length === 1 && inside[0].kind === 'name') names.add(inside[0].text.toUpperCase())
      }
      if (names.size) scopes.push({ start: top.open, end: i, names })
    }
  })
  return scopes
}

/** Rewrites `open(inner)` calls of one function, innermost first, with `replace(inner)`. */
function unwrapCalls(formula: string, open: string, replace: (inner: string) => string): string {
  let out = formula
  for (let at = out.lastIndexOf(open); at !== -1; at = out.lastIndexOf(open, at - 1)) {
    let depth = 0
    let end = -1
    for (let i = at + open.length - 1; i < out.length; i++) {
      if (out[i] === '(') depth++
      else if (out[i] === ')' && --depth === 0) {
        end = i
        break
      }
    }
    if (end !== -1) out = out.slice(0, at) + replace(out.slice(at + open.length, end)) + out.slice(end + 1)
    if (at === 0) break
  }
  return out
}

/**
 * Turns the formula text stored in a file into what a user types: drops Excel's storage
 * prefixes, and writes the spill-range and implicit-intersection helpers back as the
 * operators they stand for (`_xlfn.ANCHORARRAY(D1)` is `D1#`, `_xlfn.SINGLE(x)` is `@x`).
 */
export function stripFormulaPrefixes(formula: string): string {
  let out = formula
  if (out.includes('_xlfn.ANCHORARRAY(')) out = unwrapCalls(out, '_xlfn.ANCHORARRAY(', (inner) => `${inner}#`)
  if (out.includes('_xlfn.SINGLE(')) out = unwrapCalls(out, '_xlfn.SINGLE(', (inner) => `@${inner}`)
  return out.replace(/_xlfn\.|_xlws\.|_xlpm\.|_xludf\./g, '')
}

const SPILL_REFERENCE = /((?:'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]{1,3}\$?\d+#/g

/**
 * Turns a typed formula into the text Excel stores: newer functions get their `_xlfn.`
 * prefix, LET and LAMBDA parameter names get `_xlpm.` wherever they are in scope, and
 * the spill-range operator `D1#` becomes `_xlfn.ANCHORARRAY(D1)`. Text inside quotes is
 * left alone. Without these Excel shows #NAME? until the cell is re-entered.
 */
export function addFormulaPrefixes(formula: string): string {
  // The spill operator first, outside quoted text, so the name it becomes is tokenized below.
  const prepared = formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => (i % 2 === 1 ? part : part.replace(SPILL_REFERENCE, (match) => `_xlfn.ANCHORARRAY(${match.slice(0, -1)})`)))
    .join('')
  const tokens = tokenize(prepared)
  const scopes = parameterScopes(tokens)
  return tokens
    .map((token, i) => {
      if (token.kind !== 'name') return token.text
      const upper = token.text.toUpperCase()
      const next = tokens[i + 1]
      // `name!` is a sheet, never a parameter.
      if (next?.text !== '!' && scopes.some((scope) => i > scope.start && i < scope.end && scope.names.has(upper))) return `_xlpm.${token.text}`
      if (next?.kind !== 'open') return token.text
      if (XLWS_FUNCTIONS.has(upper)) return `_xlfn._xlws.${token.text}`
      if (XLFN_FUNCTIONS.has(upper)) return `_xlfn.${token.text}`
      return token.text
    })
    .join('')
}

// ---------------------------------------------------------------------------
// Which formulas need array evaluation
// ---------------------------------------------------------------------------

/**
 * Functions that take a whole range (or array) in some argument positions even when a
 * formula is evaluated the old, one-cell way. `true` means every argument; otherwise
 * a test on the argument's position and the number of arguments.
 */
type RangePositions = true | ((index: number, count: number) => boolean)
const RANGE_ARGUMENTS = new Map<string, RangePositions>()
const allow = (names: string, positions: RangePositions) => {
  for (const name of names.split(/\s+/)) RANGE_ARGUMENTS.set(name, positions)
}
allow(
  `SUM SUMSQ PRODUCT AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MIN MAX MINA MAXA MEDIAN MODE MODE.SNGL STDEV STDEV.S
  STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA AND OR XOR SUMPRODUCT ROWS COLUMNS AREAS CONCAT GEOMEAN
  HARMEAN AVEDEV DEVSQ KURT SKEW SKEW.P SUMX2MY2 SUMX2PY2 SUMXMY2 CORREL PEARSON RSQ SLOPE INTERCEPT STEYX COVAR
  COVARIANCE.P COVARIANCE.S`,
  true,
)
allow(
  `LARGE SMALL PERCENTILE PERCENTILE.INC PERCENTILE.EXC QUARTILE QUARTILE.INC QUARTILE.EXC TRIMMEAN COUNTIF INDEX IRR
  MIRR OFFSET PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC`,
  (i) => i === 0,
)
allow('NPV SUBTOTAL', (i) => i >= 1)
allow('TEXTJOIN AGGREGATE', (i) => i >= 2)
allow('RANK RANK.EQ RANK.AVG MATCH XMATCH VLOOKUP HLOOKUP', (i) => i === 1)
allow('LOOKUP XLOOKUP FORECAST FORECAST.LINEAR XNPV', (i) => i === 1 || i === 2)
allow('XIRR', (i) => i === 0 || i === 1)
allow('NETWORKDAYS WORKDAY', (i) => i === 2)
allow('NETWORKDAYS.INTL WORKDAY.INTL', (i) => i === 3)
allow('SUMIF AVERAGEIF DSUM DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DVAR DVARP', (i) => i === 0 || i === 2)
allow('SUMIFS AVERAGEIFS MAXIFS MINIFS', (i) => i === 0 || i % 2 === 1)
allow('COUNTIFS', (i) => i % 2 === 0)

/** Functions whose result is an array (beyond the spilling ones), or whose parameters may hold one. */
const ARRAY_RESULT_FUNCTIONS = new Set(
  `LAMBDA TRANSPOSE MMULT MINVERSE FREQUENCY LINEST LOGEST TREND GROWTH MUNIT MODE.MULT REDUCE`.split(/\s+/),
)

const SHEET_PREFIX = String.raw`(?:(?:'(?:[^']|'')+'|[A-Za-z0-9_.]+)!)?`
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d+`
const AT = {
  string: /"(?:[^"]|"")*"/y,
  error: /#(?:N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/y,
  call: /([A-Za-z_][A-Za-z0-9_.]*)\s*\(/y,
  cells: new RegExp(String.raw`${SHEET_PREFIX}(${CELL})(?::(${CELL}))?(#)?(?![A-Za-z0-9_.(])`, 'y'),
  columnsOrRows: new RegExp(String.raw`${SHEET_PREFIX}(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![A-Za-z0-9_.(])`, 'y'),
  number: /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y,
  name: new RegExp(String.raw`${SHEET_PREFIX}[A-Za-z_\\][A-Za-z0-9_.\\?]*`, 'y'),
  bareName: /[A-Za-z_\\][A-Za-z0-9_.\\?]*/y,
  binary: /<>|<=|>=|[-+*/^&=<>]/y,
}

type OperandKind = 'scalar' | 'range'

/**
 * True when a formula gives a different answer under Excel's old one-cell evaluation
 * than under array evaluation, which is how this app always calculates.
 *
 * Excel decides per cell: a formula stored without the dynamic-array mark is evaluated
 * the old way, where a range used where one value is expected is silently cut down to
 * the cell in the formula's own row or column. `=SUM(A1:A5*B1:B5)` then returns one
 * product instead of the sum of five. Such formulas must be stored as dynamic-array
 * formulas even though they fill a single cell.
 *
 * The check is conservative: anything it cannot prove safe is reported as needing array
 * evaluation, which is always correct in Excel (it only costs the mark on that cell).
 */
export function needsArrayEvaluation(formula: string): boolean {
  let pos = 0
  let needed = false
  /** Names defined by enclosing LET calls, innermost last, with what each one holds. */
  const scopes: Array<Map<string, OperandKind>> = []

  const match = (pattern: RegExp): RegExpExecArray | null => {
    pattern.lastIndex = pos
    const found = pattern.exec(formula)
    if (found) pos = pattern.lastIndex
    return found
  }
  const skipSpaces = () => {
    while (formula[pos] === ' ' || formula[pos] === '\n' || formula[pos] === '\t' || formula[pos] === '\r') pos++
  }

  /** One argument or parenthesised expression: operands joined by operators. */
  const expression = (arrayContext: boolean): OperandKind => {
    const kinds: OperandKind[] = []
    let operators = false
    for (;;) {
      skipSpaces()
      while (formula[pos] === '-' || formula[pos] === '+') {
        operators = true
        pos++
        skipSpaces()
      }
      kinds.push(operand(arrayContext))
      skipSpaces()
      while (formula[pos] === '%') {
        operators = true
        pos++
        skipSpaces()
      }
      if (!match(AT.binary)) break
      operators = true
    }
    const anyRange = kinds.includes('range')
    // Arithmetic on a whole range is exactly what one-cell evaluation gets wrong.
    if (operators && anyRange && !arrayContext) needed = true
    return anyRange ? 'range' : 'scalar'
  }

  /** LET(name, value, ..., result): each name stands for its value in what follows. */
  const letCall = (arrayContext: boolean): OperandKind => {
    const scope = new Map<string, OperandKind>()
    scopes.push(scope)
    let result: OperandKind = 'scalar'
    for (;;) {
      skipSpaces()
      const start = pos
      const name = match(AT.bareName)
      skipSpaces()
      if (name && formula[pos] === ',') {
        pos++
        scope.set(name[0].toUpperCase(), expression(arrayContext))
        skipSpaces()
        if (formula[pos] === ',') {
          pos++
          continue
        }
        needed = true // a name without a result after it
        break
      }
      pos = start
      result = expression(arrayContext)
      skipSpaces()
      if (formula[pos] === ')') pos++
      else needed = true
      break
    }
    scopes.pop()
    return result
  }

  const call = (name: string, arrayContext: boolean): OperandKind => {
    const fn = name.toUpperCase()
    if (fn === 'LET') return letCall(arrayContext)
    // SUMPRODUCT evaluates the arithmetic inside it over whole ranges in every version of Excel.
    const inner = arrayContext || fn === 'SUMPRODUCT'
    const kinds: OperandKind[] = []
    const texts: string[] = []
    skipSpaces()
    if (formula[pos] === ')') pos++
    else {
      for (;;) {
        skipSpaces()
        const start = pos
        kinds.push(formula[pos] === ',' || formula[pos] === ')' ? 'scalar' : expression(inner))
        texts.push(formula.slice(start, pos).trim())
        skipSpaces()
        if (formula[pos] === ',') {
          pos++
          continue
        }
        if (formula[pos] === ')') pos++
        else needed = true // unbalanced or something this scanner does not understand
        break
      }
    }
    if (SPILLING_FUNCTIONS.has(fn) || ARRAY_RESULT_FUNCTIONS.has(fn)) {
      needed = true
      return 'range'
    }
    // ROW and COLUMN of a range give one number per row or column.
    if ((fn === 'ROW' || fn === 'COLUMN') && kinds[0] === 'range') needed = true
    const positions = RANGE_ARGUMENTS.get(fn)
    kinds.forEach((kind, i) => {
      if (kind === 'range' && !(positions === true || positions?.(i, kinds.length))) needed = true
    })
    if (fn === 'INDIRECT') return 'range'
    if (fn === 'OFFSET') return kinds.length >= 4 && !(texts[3] === '1' && (texts[4] ?? '1') === '1') ? 'range' : kinds[0] ?? 'scalar'
    // INDEX returns a whole row or column when an index is 0 or left out.
    if (fn === 'INDEX') return kinds.length < 3 || texts.slice(1, 3).some((text) => text === '' || text === '0') ? 'range' : 'scalar'
    return 'scalar'
  }

  const operand = (arrayContext: boolean): OperandKind => {
    // "@" is Excel's explicit "this row only": whatever follows is cut down to a single value.
    const single = formula[pos] === '@'
    while (formula[pos] === '@') pos++
    let kind: OperandKind = 'scalar'
    let found: RegExpExecArray | null
    if (match(AT.string) || match(AT.error)) kind = 'scalar'
    else if (formula[pos] === '{') {
      const close = formula.indexOf('}', pos)
      if (close < 0) needed = true
      pos = close < 0 ? formula.length : close + 1
      kind = 'range'
    } else if (formula[pos] === '(') {
      pos++
      kind = expression(arrayContext)
      skipSpaces()
      if (formula[pos] === ')') pos++
      else needed = true
    } else if ((found = match(AT.call))) kind = call(found[1], arrayContext)
    else if ((found = match(AT.cells))) {
      if (found[3]) needed = true // A1# refers to a whole spilled array
      kind = found[3] || (found[2] && found[2].replace(/\$/g, '').toUpperCase() !== found[1].replace(/\$/g, '').toUpperCase()) ? 'range' : 'scalar'
    } else if (match(AT.columnsOrRows)) kind = 'range'
    else if (match(AT.number)) kind = 'scalar'
    else if ((found = match(AT.name))) {
      // A LET name holds whatever it was given. Any other name is a defined name or table
      // column whose size is unknown here, so it is treated as a range.
      const bound = scopes.map((scope) => scope.get(found![0].toUpperCase())).filter(Boolean).pop()
      kind = bound ?? (/^(?:TRUE|FALSE)$/i.test(found[0]) ? 'scalar' : 'range')
      while (formula[pos] === '[') {
        const close = formula.indexOf(']', pos)
        pos = close < 0 ? formula.length : close + 1
        while (formula[pos] === ']') pos++
      }
    } else {
      needed = true
      pos++
    }
    // A result called straight away, as in LAMBDA(x,x+1)(41).
    if (formula[pos] === '(') needed = true
    // A range built from computed ends, as in A1:INDEX(B:B,5).
    if (formula[pos] === ':') {
      pos++
      operand(arrayContext)
      kind = 'range'
    }
    return single ? 'scalar' : kind
  }

  expression(false)
  skipSpaces()
  // Anything left over (a space-separated intersection, a union, unknown syntax) is not provably safe.
  return needed || pos < formula.length
}

// ---------------------------------------------------------------------------
// Colours and dates
// ---------------------------------------------------------------------------

/** An array formula as ExcelJS reads and writes it; its own type definitions leave these two fields out. */
type ArrayFormulaValue = ExcelJS.CellFormulaValue & { shareType: 'array'; ref: string }

type XlsxColor = Partial<ExcelJS.Color> & { tint?: number; indexed?: number }

function applyTint(hex: string, tint: number): string {
  const channel = (i: number) => {
    const c = Number.parseInt(hex.slice(i, i + 2), 16)
    const v = tint < 0 ? c * (1 + tint) : c + (255 - c) * tint
    return Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0')
  }
  return `${channel(0)}${channel(2)}${channel(4)}`.toUpperCase()
}

function colorIn(color: XlsxColor | undefined): string | undefined {
  if (!color) return undefined
  if (color.argb) return `#${color.argb.length === 8 ? color.argb.slice(2) : color.argb}`.toUpperCase()
  if (typeof color.theme === 'number' && THEME_COLORS[color.theme]) {
    return `#${color.tint ? applyTint(THEME_COLORS[color.theme], color.tint) : THEME_COLORS[color.theme]}`
  }
  return undefined
}

function colorOut(rgb: string | null | undefined | void): { argb: string } | undefined {
  if (!rgb) return undefined
  const short = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(rgb)
  if (short) return { argb: `FF${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`.toUpperCase() }
  const hex = /^#?([0-9a-f]{6})$/i.exec(rgb)
  if (hex) return { argb: `FF${hex[1].toUpperCase()}` }
  const fn = /^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(rgb)
  if (fn) return { argb: `FF${[fn[1], fn[2], fn[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')}`.toUpperCase() }
  return undefined
}

function dateToSerial(date: Date, date1904: boolean): number {
  const serial = date.getTime() / MS_PER_DAY + EXCEL_EPOCH_OFFSET_DAYS
  return date1904 ? serial - 1462 : serial
}

// ---------------------------------------------------------------------------
// Import: xlsx -> workbook data
// ---------------------------------------------------------------------------

function styleIn(cell: ExcelJS.Cell): IStyleData | null {
  const s: IStyleData = {}
  const font = cell.font
  if (font) {
    // Excel stamps its default font on every styled cell. Treat it as "no font chosen"
    // so those cells use this app's default instead of a font that may not be installed.
    const isDefaultFont = !font.name || EXCEL_DEFAULT_FONTS.has(font.name)
    if (!isDefaultFont) s.ff = font.name
    if (font.size && !(isDefaultFont && font.size === 11)) s.fs = font.size
    if (font.bold) s.bl = 1
    if (font.italic) s.it = 1
    if (font.underline && font.underline !== 'none') s.ul = { s: 1 }
    if (font.strike) s.st = { s: 1 }
    const rgb = colorIn(font.color)
    if (rgb && rgb !== '#000000') s.cl = { rgb }
  }
  const fill = cell.fill
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const rgb = colorIn(fill.fgColor)
    if (rgb) s.bg = { rgb }
  }
  const align = cell.alignment
  if (align) {
    if (align.horizontal && H_ALIGN_IN[align.horizontal]) s.ht = H_ALIGN_IN[align.horizontal]
    if (align.vertical && V_ALIGN_IN[align.vertical]) s.vt = V_ALIGN_IN[align.vertical]
    if (align.wrapText) s.tb = 3
    if (align.textRotation === 'vertical') s.tr = { a: 0, v: 1 }
    else if (typeof align.textRotation === 'number' && align.textRotation !== 0) s.tr = { a: align.textRotation }
  }
  if (cell.numFmt && cell.numFmt !== 'General') s.n = { pattern: cell.numFmt }
  const border = cell.border
  if (border) {
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = border[side]
      if (edge?.style && BORDER_IN[edge.style]) {
        bd[key] = { s: BORDER_IN[edge.style], cl: { rgb: colorIn(edge.color) ?? '#000000' } }
      }
    }
    if (Object.keys(bd).length) s.bd = bd
  }
  return Object.keys(s).length ? s : null
}

function plainText(value: unknown): string {
  if (value == null) return ''
  if (typeof value === 'object' && 'richText' in (value as object)) {
    return (value as ExcelJS.CellRichTextValue).richText.map((run) => run.text).join('')
  }
  return String(value)
}

function valueIn(value: ExcelJS.CellValue | undefined, date1904: boolean): Pick<ICellData, 'v' | 't'> {
  if (value === null || value === undefined) return {}
  if (typeof value === 'number') return { v: value, t: 2 }
  if (typeof value === 'string') return { v: value, t: 1 }
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  if (value instanceof Date) return { v: dateToSerial(value, date1904), t: 2 }
  if ('error' in value) return { v: String(value.error), t: 1 }
  if ('richText' in value) return { v: plainText(value), t: 1 }
  if ('hyperlink' in value) return { v: plainText(value.text), t: 1 }
  return {}
}

function cellIn(cell: ExcelJS.Cell, date1904: boolean): ICellData | null {
  const out: ICellData = {}
  if (cell.type === ExcelJS.ValueType.Formula) {
    const formula = cell.formula
    if (formula) out.f = `=${stripFormulaPrefixes(formula)}`
    // Keep Excel's last-calculated value so the sheet shows numbers before the first recalculation.
    Object.assign(out, valueIn(cell.result as ExcelJS.CellValue, date1904))
  } else if (cell.type !== ExcelJS.ValueType.Merge) {
    Object.assign(out, valueIn(cell.value, date1904))
  }
  return Object.keys(out).length ? out : null
}

export async function xlsxToWorkbook(bytes: Uint8Array, name: string): Promise<Partial<IWorkbookData>> {
  const source = new ExcelJS.Workbook()
  const copy = bytes.slice()
  await source.xlsx.load(copy.buffer)
  const date1904 = Boolean(source.properties?.date1904)

  const styles: Record<string, IStyleData> = {}
  const styleIds = new Map<string, string>()
  const internStyle = (style: IStyleData): string => {
    const key = JSON.stringify(style)
    let id = styleIds.get(key)
    if (!id) {
      id = `s${styleIds.size + 1}`
      styleIds.set(key, id)
      styles[id] = style
    }
    return id
  }

  const sheets: Record<string, Partial<IWorksheetData>> = {}
  const sheetOrder: string[] = []

  source.eachSheet((ws) => {
    const id = `sheet-${ws.id}`
    const cellData: Record<number, Record<number, ICellData>> = {}
    const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {}
    const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {}
    let lastRow = 0
    let lastColumn = 0

    // Array formulas, dynamic (spilling) or legacy (Ctrl+Shift+Enter): the file stores the formula
    // in the top-left cell of its range and plain cached values in the rest. Importing those
    // values as constants would block the spill (#SPILL!), so they are left for the formula to fill.
    const arrayRanges: Array<{ range: NonNullable<ReturnType<typeof parseRange>>; anchor: string }> = []
    ws.eachRow((row) => {
      row.eachCell((cell) => {
        const value = cell.value as Partial<ArrayFormulaValue> | null
        if (cell.type !== ExcelJS.ValueType.Formula || value?.shareType !== 'array' || !value.ref) return
        const range = parseRange(value.ref)
        if (range && (range.endRow > range.startRow || range.endColumn > range.startColumn)) arrayRanges.push({ range, anchor: cell.address })
      })
    })
    const spilledInto = (r: number, c: number, address: string) => arrayRanges.some(({ range, anchor }) => (
      anchor !== address && r >= range.startRow && r <= range.endRow && c >= range.startColumn && c <= range.endColumn
    ))

    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const r = rowNumber - 1
      if (row.height) rowData[r] = { ...rowData[r], h: Math.round(row.height * PX_PER_POINT) }
      if (row.hidden) rowData[r] = { ...rowData[r], hd: 1 }
      row.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
        const c = columnNumber - 1
        const data = (arrayRanges.length && spilledInto(r, c, cell.address) ? null : cellIn(cell, date1904)) ?? {}
        // A formula that arrives with a value is not recalculated on load, and its spill cells were
        // just left out. Dropping the cached value makes the engine calculate it, and so fill them.
        if (arrayRanges.some(({ anchor }) => anchor === cell.address)) {
          delete data.v
          delete data.t
        }
        const style = styleIn(cell)
        if (style) data.s = internStyle(style)
        if (!Object.keys(data).length) return
        ;(cellData[r] ??= {})[c] = data
        lastRow = Math.max(lastRow, r)
        lastColumn = Math.max(lastColumn, c)
      })
    })

    // `ws.columns` also covers columns that have settings but no cells (e.g. a hidden empty column).
    ;(ws.columns ?? []).forEach((column, i) => {
      if (!column) return
      if (column.width) columnData[i] = { ...columnData[i], w: Math.round(column.width * PX_PER_CHAR + COLUMN_PADDING_PX) }
      if (column.hidden) columnData[i] = { ...columnData[i], hd: 1 }
    })

    const merges: string[] = (ws.model as unknown as { merges?: string[] }).merges ?? []
    const mergeData = merges.map(parseRange).filter((r) => r !== null)

    const view = ws.views?.[0]
    const frozenColumns = view?.state === 'frozen' ? view.xSplit ?? 0 : 0
    const frozenRows = view?.state === 'frozen' ? view.ySplit ?? 0 : 0

    const sheet: Partial<IWorksheetData> = {
      id,
      name: ws.name,
      cellData,
      rowData,
      columnData,
      mergeData,
      rowCount: Math.max(1000, lastRow + 200),
      columnCount: Math.max(26, lastColumn + 10),
      hidden: ws.state === 'visible' ? 0 : 1,
      showGridlines: view?.showGridLines === false ? 0 : 1,
      freeze: {
        xSplit: frozenColumns,
        ySplit: frozenRows,
        startRow: frozenRows > 0 ? frozenRows : -1,
        startColumn: frozenColumns > 0 ? frozenColumns : -1,
      },
    }
    const tabColor = colorIn(ws.properties?.tabColor)
    if (tabColor) sheet.tabColor = tabColor

    sheets[id] = sheet
    sheetOrder.push(id)
  })

  return { name, styles, sheets, sheetOrder }
}

// ---------------------------------------------------------------------------
// Export: workbook data -> xlsx
// ---------------------------------------------------------------------------

function styleOut(style: IStyleData): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {}
  const font: Partial<ExcelJS.Font> = {}
  if (style.ff) font.name = style.ff
  if (style.fs) font.size = style.fs
  if (style.bl) font.bold = true
  if (style.it) font.italic = true
  if (style.ul?.s) font.underline = true
  if (style.st?.s) font.strike = true
  const fontColor = colorOut(style.cl?.rgb)
  if (fontColor) font.color = fontColor
  if (Object.keys(font).length) out.font = font as ExcelJS.Font

  const fillColor = colorOut(style.bg?.rgb)
  if (fillColor) out.fill = { type: 'pattern', pattern: 'solid', fgColor: fillColor }

  const alignment: Partial<ExcelJS.Alignment> = {}
  if (style.ht && H_ALIGN_OUT[style.ht]) alignment.horizontal = H_ALIGN_OUT[style.ht]
  if (style.vt && V_ALIGN_OUT[style.vt]) alignment.vertical = V_ALIGN_OUT[style.vt]
  if (style.tb === 3) alignment.wrapText = true
  if (style.tr?.v) alignment.textRotation = 'vertical'
  else if (style.tr?.a) alignment.textRotation = style.tr.a
  if (Object.keys(alignment).length) out.alignment = alignment

  if (style.n?.pattern) out.numFmt = style.n.pattern

  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = style.bd[key]
      if (edge?.s && BORDER_OUT[edge.s]) border[side] = { style: BORDER_OUT[edge.s], color: colorOut(edge.cl?.rgb) }
    }
    if (Object.keys(border).length) out.border = border
  }
  return out
}

function scalarOut(cell: ICellData): string | number | boolean | undefined {
  if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n')
  const v = cell.v
  if (v === null || v === undefined || v === '') return undefined
  if (cell.t === 3) return v === 1 || v === true || v === 'TRUE'
  if (cell.t === 2 && typeof v !== 'number') {
    const n = Number(v)
    return Number.isNaN(n) ? String(v) : n
  }
  return v
}

export interface XlsxExportOptions {
  /**
   * Returns the formula shown in a cell. Needed for cells that share a formula
   * with a neighbour and therefore store only a formula id.
   */
  resolveFormula?: (sheetId: string, row: number, column: number) => string | null | undefined
  /**
   * Where dynamic-array formulas spill, keyed by sheet id. A saved workbook does not
   * hold this (only the live formula engine does; see src/functions/spills.ts), and
   * without it Excel shows a spilling formula such as =FILTER(...) in one cell only.
   */
  spills?: Record<string, XlsxSheetSpills>
}

export interface XlsxSheetSpills {
  /** Spill range of each dynamic-array formula, by the formula cell's row then column. */
  ranges: Record<number, Record<number, { startRow: number; endRow: number; startColumn: number; endColumn: number } | null | undefined>>
  /** Calculated value of every cell inside a spill range. */
  cells: Record<number, Record<number, ICellData | null | undefined>>
}

// ---------------------------------------------------------------------------
// Dynamic arrays: the parts ExcelJS cannot write
// ---------------------------------------------------------------------------

/**
 * Excel tells a dynamic-array formula from a legacy array formula by cell metadata:
 * the cell carries cm="1", which points at this record. A workbook needs exactly one.
 */
const METADATA_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`
const METADATA_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml'
const METADATA_RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata'

/**
 * Marks the given cells as dynamic-array formulas in a workbook ExcelJS has written.
 * `dynamicCells` maps a worksheet's file number (ExcelJS's sheet id) to cell addresses.
 */
async function addDynamicArrayMetadata(xlsx: ArrayBuffer, dynamicCells: Map<number, Set<string>>): Promise<Uint8Array> {
  // Loaded on demand: most exports have no dynamic arrays.
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(xlsx)
  const edit = async (path: string, change: (xml: string) => string) => {
    const file = zip.file(path)
    if (!file) throw new Error(`The exported workbook has no ${path}.`)
    zip.file(path, change(await file.async('string')))
  }

  for (const [sheetNumber, addresses] of dynamicCells) {
    await edit(`xl/worksheets/sheet${sheetNumber}.xml`, (xml) => (
      xml.replace(/<c r="([A-Z]+\d+)"/g, (match, address: string) => (addresses.has(address) ? `${match} cm="1"` : match))
    ))
  }
  zip.file('xl/metadata.xml', METADATA_XML)
  await edit('[Content_Types].xml', (xml) => (
    xml.replace('</Types>', `<Override PartName="/xl/metadata.xml" ContentType="${METADATA_CONTENT_TYPE}"/></Types>`)
  ))
  await edit('xl/_rels/workbook.xml.rels', (xml) => {
    const used = [...xml.matchAll(/Id="rId(\d+)"/g)].map((match) => Number(match[1]))
    const id = `rId${Math.max(0, ...used) + 1}`
    return xml.replace('</Relationships>', `<Relationship Id="${id}" Type="${METADATA_RELATIONSHIP}" Target="metadata.xml"/></Relationships>`)
  })
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

export async function workbookToXlsx(data: IWorkbookData, options: XlsxExportOptions = {}): Promise<Uint8Array> {
  const target = new ExcelJS.Workbook()
  target.created = new Date()

  const styleCache = new Map<string, Partial<ExcelJS.Style>>()
  const lookupStyle = (s: ICellData['s']): Partial<ExcelJS.Style> | null => {
    if (!s) return null
    if (typeof s === 'string') {
      let cached = styleCache.get(s)
      if (!cached) {
        const def = data.styles?.[s]
        if (!def) return null
        cached = styleOut(def)
        styleCache.set(s, cached)
      }
      return cached
    }
    return styleOut(s)
  }

  /** Cells to mark as dynamic-array formulas after ExcelJS has written the file, by worksheet number. */
  const dynamicCells = new Map<number, Set<string>>()

  for (const sheetId of data.sheetOrder) {
    const sheet = data.sheets[sheetId]
    if (!sheet) continue
    const frozenColumns = sheet.freeze?.xSplit ?? 0
    const frozenRows = sheet.freeze?.ySplit ?? 0
    const ws = target.addWorksheet(sheet.name ?? sheetId, {
      state: sheet.hidden ? 'hidden' : 'visible',
      properties: sheet.tabColor ? { tabColor: colorOut(sheet.tabColor) } : undefined,
      views: [
        frozenColumns || frozenRows
          ? { state: 'frozen', xSplit: frozenColumns, ySplit: frozenRows, showGridLines: sheet.showGridlines !== 0 }
          : { state: 'normal', showGridLines: sheet.showGridlines !== 0 },
      ],
    })

    const spills = options.spills?.[sheetId]
    const dynamic = new Set<string>()

    for (const [c, column] of Object.entries(sheet.columnData ?? {})) {
      if (!column) continue
      const target = ws.getColumn(Number(c) + 1)
      if (column.w) target.width = Math.max(0, (column.w - COLUMN_PADDING_PX) / PX_PER_CHAR)
      if (column.hd) target.hidden = true
    }
    for (const [r, row] of Object.entries(sheet.rowData ?? {})) {
      if (!row) continue
      const target = ws.getRow(Number(r) + 1)
      if (row.h) target.height = row.h / PX_PER_POINT
      if (row.hd) {
        target.hidden = true
        // The xlsx writer drops rows that have neither cells nor a height, which would lose the hidden flag.
        if (!row.h) target.height = (sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PX) / PX_PER_POINT
      }
    }

    for (const [rKey, row] of Object.entries(sheet.cellData ?? {})) {
      if (!row) continue
      const r = Number(rKey)
      for (const [cKey, cell] of Object.entries(row as Record<string, ICellData | undefined>)) {
        if (!cell) continue
        const c = Number(cKey)
        const out = ws.getCell(r + 1, c + 1)
        const formula = cell.f ?? (cell.si ? options.resolveFormula?.(sheetId, r, c) : null)
        const scalar = scalarOut(cell)
        if (formula && formula.startsWith('=')) {
          const body = formula.slice(1)
          const spill = spills?.ranges[r]?.[c]
          if (spill || needsArrayEvaluation(body)) {
            // Written as an array formula over its spill range (or its own cell when it does array
            // maths but returns one value); the cm="1" that makes it dynamic is added below.
            const ref = rangeName(spill ?? { startRow: r, endRow: r, startColumn: c, endColumn: c })
            out.value = { formula: addFormulaPrefixes(body), result: scalar, shareType: 'array', ref } as ArrayFormulaValue
            dynamic.add(out.address)
          } else {
            out.value = { formula: addFormulaPrefixes(body), result: scalar } as ExcelJS.CellFormulaValue
          }
        } else if (scalar !== undefined) {
          out.value = scalar
        }
        const style = lookupStyle(cell.s)
        if (style) Object.assign(out, style)
      }
    }

    // Cached results for the cells a formula spills into, so the file shows values before Excel recalculates.
    for (const [rKey, row] of Object.entries(spills?.cells ?? {})) {
      for (const [cKey, cell] of Object.entries(row ?? {})) {
        const r = Number(rKey)
        const c = Number(cKey)
        // The formula cell itself and anything the sheet stores were written above.
        if (!cell || sheet.cellData?.[r]?.[c]?.f || sheet.cellData?.[r]?.[c]?.si) continue
        const scalar = scalarOut(cell)
        if (scalar !== undefined) ws.getCell(r + 1, c + 1).value = scalar
      }
    }

    for (const merge of sheet.mergeData ?? []) ws.mergeCells(rangeName(merge))
    if (dynamic.size) dynamicCells.set(ws.id, dynamic)
  }

  const buffer = (await target.xlsx.writeBuffer()) as ArrayBuffer
  if (dynamicCells.size) return addDynamicArrayMetadata(buffer, dynamicCells)
  return new Uint8Array(buffer)
}
