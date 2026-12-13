/**
 * Formula text in files: Excel's storage prefixes (_xlfn., _xlws., _xlpm.) are added
 * on export and removed on import, and one-cell formulas that need array evaluation
 * are found so they can be marked as dynamic-array formulas.
 */
import { toDisplayForm } from '../../tables/structured-refs'

/**
 * Functions newer than Excel 2007 are stored in files with a prefix.
 * Without it Excel shows #NAME? until the cell is re-entered.
 */
export const XLFN_FUNCTIONS = new Set(
  `ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND
  BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV
  CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P
  COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT
  F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
  FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK
  HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED
  ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST
  NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
  PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY
  RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY
  STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT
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
  SEQUENCE SORT SORTBY STOCKHISTORY TAKE TEXTSPLIT TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS`.split(/\s+/),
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
  out = out.replace(/_xlfn\.|_xlws\.|_xlpm\.|_xludf\./g, '')
  // Files store this row as `Table1[[#This Row],[Qty]]`; Excel shows `Table1[@Qty]` (src/tables).
  return out.includes('#') && out.includes('[') ? toDisplayForm(out) : out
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

// A sheet name, optionally behind an external workbook index ([1]Sheet!, or [1]! for a name in that book) or quoted with a path.
const SHEET_PREFIX = String.raw`(?:(?:'(?:[^']|'')+'|\[[^\]]+\][A-Za-z0-9_.]*|[A-Za-z0-9_.]+)!)?`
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

  /** `[...]` after a table name (or alone, inside a table): skipped as a whole, escapes and nesting honoured. */
  const structuredReference = (): OperandKind => {
    const start = pos
    let depth = 0
    for (; pos < formula.length; pos++) {
      const ch = formula[pos]
      if (ch === "'") pos++
      else if (ch === '[') depth++
      else if (ch === ']' && --depth === 0) {
        pos++
        break
      }
    }
    const body = formula.slice(start, pos)
    const thisRow = /^\[\s*@|#this\s+row/i.test(body)
    const columns = body.match(/\[(?!\s*#)[^[\]]*\]/g)?.length ?? 0
    // [@Qty] or [[#This Row],[Qty]] is one value; a column range or every column is not.
    return thisRow && !/^\[\s*@\s*\]$/.test(body) && (columns === 1 || /^\[\s*@[^[\]:]+\]$/.test(body)) && !body.includes(':') ? 'scalar' : 'range'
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
      // A structured reference: one cell's worth only for this row of one column.
      if (formula[pos] === '[') kind = structuredReference()
    } else if (formula[pos] === '[') kind = structuredReference()
    else {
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
