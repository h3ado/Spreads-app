/**
 * Formulas between OpenFormula (ODF 1.2+, what LibreOffice writes in .ods files) and
 * the Excel-style text the grid uses.
 *
 * OpenFormula: `of:=SUM([.A1:.B2];[$Sheet2.C3])`. References sit in square brackets,
 * a cell address starts with `.` (optionally after a sheet name, `$` marks an
 * absolute sheet), arguments are separated by `;`, inline arrays use `;` between
 * columns and `|` between rows, `~` is the union operator. Excel: `=SUM(A1:B2,Sheet2!C3)`,
 * `{1,2;3,4}`. String literals are copied as they are in both directions.
 */

/** Sheet name as Excel writes it before `!`: quoted unless it is a plain identifier that is not also a cell address. */
export function excelSheetName(name: string): string {
  if (/^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name)) return name
  return `'${name.replace(/'/g, "''")}'`
}

/** Sheet name as OpenFormula writes it inside a reference: quoted unless plain. */
function odsSheetName(name: string): string {
  if (/^[A-Za-z_\u00C0-\uFFFF][\w\u00C0-\uFFFF]*$/.test(name)) return name
  return `'${name.replace(/'/g, "''")}'`
}

function unquote(name: string): string {
  return name.startsWith("'") && name.endsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name
}

interface OdsRefPart {
  sheet: string | null
  address: string
}

/** One side of an OpenFormula reference: `$'My Sheet'.$A$1`, `.B2`, `Sheet1.A:A`. */
function parseRefPart(part: string): OdsRefPart | null {
  let rest = part.trim()
  if (rest.startsWith('$')) rest = rest.slice(1)
  let sheet: string | null = null
  if (rest.startsWith("'")) {
    let i = 1
    for (; i < rest.length; i++) {
      if (rest[i] === "'") {
        if (rest[i + 1] === "'") i++
        else break
      }
    }
    sheet = unquote(rest.slice(0, i + 1))
    rest = rest.slice(i + 1)
  } else {
    const dot = rest.lastIndexOf('.')
    if (dot > 0) {
      sheet = rest.slice(0, dot)
      rest = rest.slice(dot)
    }
  }
  if (!rest.startsWith('.')) return null
  const address = rest.slice(1)
  if (!/^(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+|#REF!)$/i.test(address)) return null
  return { sheet, address: address.toUpperCase() }
}

/** `[.A1:.B2]` content -> `A1:B2`, `[$Sheet2.A1]` -> `Sheet2!A1`. */
function refToExcel(inner: string): string {
  const parts: string[] = []
  let quoted = false
  let start = 0
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i]
    if (ch === "'") quoted = !quoted
    else if (ch === ':' && !quoted) {
      parts.push(inner.slice(start, i))
      start = i + 1
    }
  }
  parts.push(inner.slice(start))
  const parsed = parts.map(parseRefPart)
  if (parsed.some((part) => !part)) return inner
  const [first, second] = parsed as OdsRefPart[]
  if (first.address === '#REF!' || second?.address === '#REF!') return '#REF!'
  const prefix = first.sheet !== null ? `${excelSheetName(first.sheet)}!` : ''
  if (!second) return `${prefix}${first.address}`
  // A range across sheets (3-D) has no Excel spelling in this grid; the first sheet is kept.
  return `${prefix}${first.address}:${second.address}`
}

export interface FormulaTranslation {
  formula: string
  /** Function or syntax the other side may not understand, for the conversion report. */
  warnings: string[]
}

/** Function names that LibreOffice spells differently from Excel. */
const ODS_TO_EXCEL_FUNCTIONS: Record<string, string> = {
  'COM.MICROSOFT.': '',
  '_XLFN.': '',
  'ORG.OPENOFFICE.': '',
  'ORG.LIBREOFFICE.': '',
}

/**
 * OpenFormula -> Excel-style formula text (with the leading `=`). Accepts the `of:`
 * namespace prefix (and the older `oooc:` one, which uses the same reference syntax).
 */
export function odsFormulaToExcel(source: string): FormulaTranslation {
  const warnings: string[] = []
  let text = source.trim()
  const ns = /^([a-z]+):=/i.exec(text)
  if (ns) {
    if (!/^(of|oooc)$/i.test(ns[1])) warnings.push(`formula namespace "${ns[1]}"`)
    text = text.slice(ns[1].length + 1)
  }
  if (!text.startsWith('=')) text = `=${text}`
  let out = ''
  let braces = 0
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '"') {
      // String literal: copied up to its closing quote ("" is an escaped quote).
      let j = i + 1
      for (; j < text.length; j++) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') j++
          else break
        }
      }
      out += text.slice(i, j + 1)
      i = j
      continue
    }
    if (ch === '[') {
      let j = i + 1
      let quoted = false
      for (; j < text.length; j++) {
        if (text[j] === "'") quoted = !quoted
        else if (text[j] === ']' && !quoted) break
      }
      out += refToExcel(text.slice(i + 1, j))
      i = j
      continue
    }
    if (ch === '{') braces++
    if (ch === '}') braces = Math.max(0, braces - 1)
    // Argument separator, and the column separator of an inline array: both are "," in Excel.
    if (ch === ';') {
      out += ','
      continue
    }
    if (ch === '|' && braces) {
      out += ';'
      continue
    }
    if (ch === '~') {
      out += ','
      continue
    }
    out += ch
  }
  // Prefixed function names, and TRUE()/FALSE() written as functions.
  out = out.replace(/\b(COM\.MICROSOFT\.|_XLFN\.|ORG\.OPENOFFICE\.|ORG\.LIBREOFFICE\.)([A-Z][A-Z0-9.]*)\s*\(/gi, (whole, prefix: string, name: string) => {
    if (/^ORG\./i.test(prefix)) warnings.push(`LibreOffice function ${name}`)
    return `${ODS_TO_EXCEL_FUNCTIONS[prefix.toUpperCase()] ?? ''}${name}(`
  })
  out = out.replace(/\b(TRUE|FALSE)\(\)/gi, (_, name: string) => name.toUpperCase())
  return { formula: out, warnings }
}

/** Excel functions that OpenFormula writes with a COM.MICROSOFT. prefix (newer Excel-only functions). */
const EXCEL_ONLY = new Set(['IFS', 'SWITCH', 'MAXIFS', 'MINIFS', 'CONCAT', 'TEXTJOIN', 'XLOOKUP', 'XMATCH', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'LET', 'LAMBDA'])

const REF = /(?:(?:'(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)!)?(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)/y

/** Excel-style formula text -> OpenFormula with the `of:` prefix. */
export function excelFormulaToOds(source: string): FormulaTranslation {
  const warnings: string[] = []
  const text = source.startsWith('=') ? source.slice(1) : source
  let out = ''
  let braces = 0
  let i = 0
  const wordBefore = () => /[\w.$\u00C0-\uFFFF]$/.test(out)
  while (i < text.length) {
    const ch = text[i]
    if (ch === '"') {
      let j = i + 1
      for (; j < text.length; j++) {
        if (text[j] === '"') {
          if (text[j + 1] === '"') j++
          else break
        }
      }
      out += text.slice(i, j + 1)
      i = j + 1
      continue
    }
    if (ch === '{') braces++
    if (ch === '}') braces = Math.max(0, braces - 1)
    if (ch === ',') {
      out += ';'
      i++
      continue
    }
    if (ch === ';' && braces) {
      out += '|'
      i++
      continue
    }
    if (!wordBefore() && (ch === "'" || ch === '$' || /[A-Za-z0-9_\u00C0-\uFFFF]/.test(ch))) {
      REF.lastIndex = i
      const m = REF.exec(text)
      if (m) {
        const end = i + m[0].length
        const next = text[end] ?? ''
        // Not a function name (LOG10(), not part of a longer name (A1B), not a number (1.5).
        const isRef = next !== '(' && !/[\w.\u00C0-\uFFFF]/.test(next)
        if (isRef) {
          out += `[${refToOds(m[0])}]`
          i = end
          continue
        }
      }
      // A name or function: copied whole.
      const word = /^[\w.\u00C0-\uFFFF$]+/.exec(text.slice(i))?.[0] ?? ch
      if (text[i + word.length] === '(' && EXCEL_ONLY.has(word.toUpperCase())) out += `COM.MICROSOFT.${word.toUpperCase()}`
      else out += word
      i += word.length
      continue
    }
    out += ch
    i++
  }
  return { formula: `of:=${out}`, warnings }
}

/** `Sheet 2!A1:B2` -> `$'Sheet 2'.A1:.B2`, `A1` -> `.A1`. */
function refToOds(ref: string): string {
  let sheet: string | null = null
  let address = ref
  const bang = ref.lastIndexOf('!')
  if (bang >= 0) {
    sheet = unquote(ref.slice(0, bang))
    address = ref.slice(bang + 1)
  }
  const [a, b] = address.split(':')
  const first = sheet !== null ? `$${odsSheetName(sheet)}.${a}` : `.${a}`
  return b === undefined ? first : `${first}:.${b}`
}
