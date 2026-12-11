// @ts-check
/**
 * CSV for data connections, parsed as the bytes arrive so a large download is
 * never held as one string: RFC 4180 quoting (doubled quotes, delimiters and
 * line breaks inside quotes), CRLF/LF/CR line ends, a byte-order mark, any
 * one-character delimiter (or detection from the first line), and text
 * encodings through TextDecoder (utf-8, utf-16le, windows-1252, iso-8859-1…).
 * Same rules as the file importer's parser (src/io/csv.ts), which works on a
 * whole string.
 */
import { typeColumns, uniqueNames } from './table.mjs'

/** @typedef {import('./table.mjs').Table} Table */
/** @typedef {{ delimiter?: string, header?: boolean, encoding?: string }} CsvOptions */

export const ENCODINGS = ['utf-8', 'utf-16le', 'utf-16be', 'windows-1252', 'iso-8859-1', 'iso-8859-15', 'shift_jis', 'gb18030', 'big5', 'euc-kr']

/** The delimiter a first line most likely uses: tab, semicolon, pipe or comma. @param {string} line */
export function detectDelimiter(line) {
  let best = ','
  let bestCount = 0
  for (const candidate of [',', '\t', ';', '|']) {
    let count = 0
    let quoted = false
    for (const ch of line) {
      if (ch === '"') quoted = !quoted
      else if (!quoted && ch === candidate) count++
    }
    if (count > bestCount) {
      best = candidate
      bestCount = count
    }
  }
  return best
}

/**
 * An incremental CSV parser. `push(text)` parses what it can and calls `onRow`
 * for every complete row; `end()` flushes the last one. `onRow` returning false
 * stops parsing (the row cap).
 * @param {{ delimiter?: string, onRow: (row: string[]) => boolean | void }} options
 */
export function createCsvParser(options) {
  /** @type {string | null} */
  let delimiter = options.delimiter || null
  /** @type {string[]} */
  let row = []
  let field = ''
  let quoted = false
  /** The previous field was quoted and closed: a quote now is a doubled quote. */
  let closedQuote = false
  let pendingCR = false
  let first = true
  let stopped = false
  /** Text held back until a first line ending tells the delimiter. */
  let head = ''

  const emit = () => {
    row.push(field)
    field = ''
    const done = options.onRow(row) === false
    row = []
    if (done) stopped = true
  }

  /** @param {string} text */
  const parse = (text) => {
    const d = /** @type {string} */ (delimiter)
    for (let i = 0; i < text.length && !stopped; i++) {
      const ch = text[i]
      if (pendingCR) {
        pendingCR = false
        if (ch === '\n') continue
      }
      if (quoted) {
        if (ch === '"') {
          quoted = false
          closedQuote = true
        } else field += ch
        continue
      }
      if (ch === '"') {
        if (closedQuote) {
          // "" inside a quoted field: a literal quote, and the field goes on.
          field += '"'
          quoted = true
          closedQuote = false
        } else if (field === '') quoted = true
        else field += ch
        continue
      }
      closedQuote = false
      if (ch === d) {
        row.push(field)
        field = ''
      } else if (ch === '\n' || ch === '\r') {
        if (ch === '\r') pendingCR = true
        emit()
      } else field += ch
    }
  }

  return {
    /** @param {string} text */
    push(text) {
      if (stopped || !text) return
      if (first) {
        first = false
        if (text.charCodeAt(0) === 0xfeff) text = text.slice(1)
      }
      if (!delimiter) {
        head += text
        const end = head.search(/[\r\n]/)
        if (end < 0 && head.length < 65536) return
        delimiter = detectDelimiter(end < 0 ? head : head.slice(0, end))
        text = head
        head = ''
      }
      parse(text)
    },
    end() {
      if (!delimiter) {
        delimiter = detectDelimiter(head)
        parse(head)
        head = ''
      }
      if (!stopped && (field !== '' || row.length || quoted || closedQuote)) emit()
    },
    get delimiter() {
      return delimiter ?? ','
    },
    get stopped() {
      return stopped
    },
  }
}

/** @param {string} encoding */
export function decoderFor(encoding) {
  const label = (encoding || 'utf-8').trim().toLowerCase()
  try {
    return new TextDecoder(label, { fatal: false, ignoreBOM: false })
  } catch {
    throw Object.assign(new Error(`The text encoding "${encoding}" is not supported.`), { code: 'invalid-request' })
  }
}

/**
 * Collects parsed rows into a table, with or without a header row, stopping at
 * `maxRows` data rows.
 * @param {CsvOptions & { maxRows: number }} options
 */
export function createCsvTableBuilder(options) {
  const header = options.header !== false
  /** @type {string[] | null} */
  let names = null
  /** @type {import('./table.mjs').Value[][]} */
  const rows = []
  let width = 0
  let truncated = false
  const parser = createCsvParser({
    delimiter: options.delimiter,
    onRow: (row) => {
      if (header && !names) {
        names = row
        return true
      }
      // A blank line (one empty field) is not a record.
      if (row.length === 1 && row[0] === '') return true
      if (rows.length >= options.maxRows) {
        truncated = true
        return false
      }
      if (row.length > width) width = row.length
      rows.push(row)
      return true
    },
  })
  const decoder = decoderFor(options.encoding ?? 'utf-8')
  return {
    /** @param {Uint8Array} bytes */
    write(bytes) {
      parser.push(decoder.decode(bytes, { stream: true }))
      return !parser.stopped
    },
    /** @returns {Table} */
    finish() {
      parser.push(decoder.decode())
      parser.end()
      const headerRow = /** @type {string[]} */ (names ?? [])
      const count = Math.max(width, headerRow.length)
      const columnNames = uniqueNames(Array.from({ length: count }, (_, i) => headerRow[i] ?? ''))
      for (const row of rows) while (row.length < count) row.push(null)
      return { columns: typeColumns(rows, columnNames), rows, truncated }
    },
  }
}

/**
 * Parses a whole CSV text (tests and small inputs).
 * @param {string | Uint8Array} input
 * @param {CsvOptions & { maxRows?: number }} [options]
 * @returns {Table}
 */
export function parseCsvTable(input, options = {}) {
  const builder = createCsvTableBuilder({ ...options, encoding: typeof input === 'string' ? 'utf-8' : options.encoding, maxRows: options.maxRows ?? Number.MAX_SAFE_INTEGER })
  builder.write(typeof input === 'string' ? new TextEncoder().encode(input) : input)
  return builder.finish()
}
