/**
 * Number and date formatting for chart labels, using Excel number-format
 * patterns so an axis reads the same as the cells it was built from.
 * Covers the patterns people actually chart (fixed decimals, thousands
 * separators, percent, currency, scientific, scaling commas, dates and times);
 * anything more exotic falls back to a plain number.
 */

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

const MS_PER_DAY = 86_400_000
/** Excel's day 0 is 1899-12-30 once its phantom 1900-02-29 is accounted for. */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30)

/** Excel serial number to a UTC date (charts never need a time zone). */
export function serialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(serial * MS_PER_DAY))
}

export function dateToSerial(date: Date): number {
  return (date.getTime() - EXCEL_EPOCH) / MS_PER_DAY
}

/** Removes quoted text, escapes, colours and locale tags so only format codes remain. */
function codesOnly(pattern: string): string {
  return pattern
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/[_*]./g, '')
}

function firstSection(pattern: string, value: number): string {
  const sections: string[] = []
  let current = ''
  let quoted = false
  for (let i = 0; i < pattern.length; i++) {
    const char = pattern[i]
    if (char === '"') quoted = !quoted
    if (char === '\\' && !quoted) {
      current += char + (pattern[i + 1] ?? '')
      i += 1
    } else if (char === ';' && !quoted) {
      sections.push(current)
      current = ''
    } else {
      current += char
    }
  }
  sections.push(current)
  if (value < 0 && sections.length > 1) return sections[1]
  if (value === 0 && sections.length > 2) return sections[2]
  return sections[0]
}

const isGeneral = (pattern: string | null | undefined): boolean => !pattern || /^general$/i.test(pattern.trim()) || pattern.trim() === '@'

/** True for patterns that show a date or a time rather than a number. */
export function isDatePattern(pattern: string | null | undefined): boolean {
  if (isGeneral(pattern)) return false
  const codes = codesOnly(firstSection(pattern as string, 1))
  if (/[0#?]/.test(codes)) return false
  return /[ymdhs]/i.test(codes)
}

function pad(value: number, width: number): string {
  return String(value).padStart(width, '0')
}

function formatDate(serial: number, pattern: string): string {
  const date = serialToDate(serial)
  const hour12 = /AM\/PM|A\/P/i.test(codesOnly(pattern))
  let out = ''
  let lastWasHour = false
  let i = 0
  while (i < pattern.length) {
    const char = pattern[i]
    if (char === '"') {
      const end = pattern.indexOf('"', i + 1)
      out += pattern.slice(i + 1, end < 0 ? pattern.length : end)
      i = end < 0 ? pattern.length : end + 1
      continue
    }
    if (char === '\\') {
      out += pattern[i + 1] ?? ''
      i += 2
      continue
    }
    if (char === '[') {
      const end = pattern.indexOf(']', i)
      i = end < 0 ? pattern.length : end + 1
      continue
    }
    const ampm = /^(AM\/PM|A\/P)/i.exec(pattern.slice(i))
    if (ampm) {
      const pm = date.getUTCHours() >= 12
      out += ampm[1].length === 3 ? (pm ? 'P' : 'A') : pm ? 'PM' : 'AM'
      i += ampm[1].length
      continue
    }
    const lower = char.toLowerCase()
    if ('ymdhs'.includes(lower)) {
      let run = 1
      while (pattern[i + run]?.toLowerCase() === lower) run += 1
      if (lower === 'y') out += run <= 2 ? pad(date.getUTCFullYear() % 100, 2) : String(date.getUTCFullYear())
      else if (lower === 'd') {
        if (run === 1) out += date.getUTCDate()
        else if (run === 2) out += pad(date.getUTCDate(), 2)
        else if (run === 3) out += DAYS[date.getUTCDay()].slice(0, 3)
        else out += DAYS[date.getUTCDay()]
      } else if (lower === 'h') {
        const hours = hour12 ? date.getUTCHours() % 12 || 12 : date.getUTCHours()
        out += run === 1 ? hours : pad(hours, 2)
      } else if (lower === 's') {
        out += run === 1 ? date.getUTCSeconds() : pad(date.getUTCSeconds(), 2)
      } else {
        // `m` means minutes right after hours or right before seconds, otherwise months.
        const rest = codesOnly(pattern.slice(i + run))
        const minutes = lastWasHour || /^[^a-z]*s/i.test(rest)
        if (minutes) out += run === 1 ? date.getUTCMinutes() : pad(date.getUTCMinutes(), 2)
        else if (run === 1) out += date.getUTCMonth() + 1
        else if (run === 2) out += pad(date.getUTCMonth() + 1, 2)
        else if (run === 3) out += MONTHS[date.getUTCMonth()].slice(0, 3)
        else if (run === 4) out += MONTHS[date.getUTCMonth()]
        else out += MONTHS[date.getUTCMonth()][0]
      }
      lastWasHour = lower === 'h'
      i += run
      continue
    }
    if (char === '_' || char === '*') {
      i += 2
      continue
    }
    out += char
    i += 1
  }
  return out
}

function group(digits: string): string {
  return digits.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
}

/** Plain number with thousands separators and no trailing noise from binary floats. */
export function formatGeneral(value: number): string {
  if (!Number.isFinite(value)) return ''
  const abs = Math.abs(value)
  if (abs !== 0 && (abs >= 1e15 || abs < 1e-7)) return value.toExponential(2).replace('e', 'E')
  const rounded = Number(value.toPrecision(10))
  const [whole, fraction] = Math.abs(rounded).toString().split('.')
  return `${rounded < 0 ? '-' : ''}${group(whole)}${fraction ? `.${fraction}` : ''}`
}

/** Literal text of a pattern fragment: quotes and escapes resolved, format codes dropped. */
function literal(fragment: string): string {
  let out = ''
  for (let i = 0; i < fragment.length; i++) {
    const char = fragment[i]
    if (char === '"') {
      const end = fragment.indexOf('"', i + 1)
      out += fragment.slice(i + 1, end < 0 ? fragment.length : end)
      i = end < 0 ? fragment.length : end
    } else if (char === '\\') {
      out += fragment[i + 1] ?? ''
      i += 1
    } else if (char === '[') {
      const end = fragment.indexOf(']', i)
      const tag = fragment.slice(i + 1, end < 0 ? fragment.length : end)
      // `[$€-407]` carries a currency symbol; colours and conditions carry nothing to print.
      if (tag.startsWith('$')) out += tag.slice(1).split('-')[0]
      i = end < 0 ? fragment.length : end
    } else if (char === '_' || char === '*') {
      i += 1
    } else {
      out += char
    }
  }
  return out
}

/** Start and end of the digit placeholders (`#,##0.00`, `0.0E+00`) in a raw pattern section. */
function placeholderSpan(section: string): [number, number] {
  let start = -1
  let end = -1
  for (let i = 0; i < section.length; i++) {
    const char = section[i]
    if (start < 0) {
      // Skip everything that is literal text before the first placeholder.
      if (char === '"') i = Math.max(i, section.indexOf('"', i + 1) < 0 ? section.length : section.indexOf('"', i + 1))
      else if (char === '[') i = section.indexOf(']', i) < 0 ? section.length : section.indexOf(']', i)
      else if (char === '\\' || char === '_' || char === '*') i += 1
      else if ('0#?'.includes(char) || (char === '.' && '0#?'.includes(section[i + 1] ?? ' '))) {
        start = i
        end = i + 1
      }
      continue
    }
    if ('0#?,.'.includes(char)) end = i + 1
    else if (/e/i.test(char) && /[+-]/.test(section[i + 1] ?? '')) {
      end = i + 2
      i += 1
    } else break
  }
  return start < 0 ? [section.length, section.length] : [start, end]
}

function formatNumber(value: number, section: string, negativeSection: boolean): string {
  const codes = codesOnly(section)
  const match = /(?:[0#?]|\.(?=[0#?]))[0#?,.]*(?:E[+-]0+)?/i.exec(codes)
  if (!match) return literal(section) || formatGeneral(value)

  // Locate the same placeholder run in the raw section to split prefix and suffix text.
  const [start, end] = placeholderSpan(section)
  const prefix = literal(section.slice(0, start))
  const suffix = literal(section.slice(end))

  const body = match[0]
  const percent = (codes.match(/%/g) ?? []).length
  let scaled = Math.abs(value) * 100 ** percent

  const exponent = /E([+-])(0+)/i.exec(body)
  const mantissa = exponent ? body.slice(0, exponent.index) : body
  // Commas after the last digit placeholder each divide by a thousand ("#,##0," shows thousands).
  const scaling = /,+$/.exec(mantissa)?.[0].length ?? 0
  scaled /= 1000 ** scaling
  const core = mantissa.replace(/,+$/, '')
  const [wholeCodes, fractionCodes = ''] = core.split('.')
  const grouped = wholeCodes.includes(',')
  const maxDecimals = fractionCodes.replace(/[^0#?]/g, '').length
  const minDecimals = fractionCodes.replace(/[^0]/g, '').length
  const minWhole = wholeCodes.replace(/[^0]/g, '').length

  let text: string
  if (exponent) {
    const [m, e] = scaled.toExponential(maxDecimals).split('e')
    const power = Number(e)
    text = `${m}E${power < 0 ? '-' : exponent[1] === '+' ? '+' : ''}${pad(Math.abs(power), exponent[2].length)}`
  } else {
    let [whole, fraction = ''] = scaled.toFixed(maxDecimals).split('.')
    while (fraction.length > minDecimals && fraction.endsWith('0')) fraction = fraction.slice(0, -1)
    whole = whole.padStart(minWhole, '0')
    if (minWhole === 0 && whole === '0' && fraction) whole = ''
    text = `${grouped ? group(whole) : whole}${fraction ? `.${fraction}` : ''}`
  }
  // A dedicated negative section spells out its own sign (or brackets).
  const sign = value < 0 && !negativeSection && Number(text.replace(/[^0-9.]/g, '')) !== 0 ? '-' : ''
  return `${sign}${prefix}${text}${suffix}`
}

/**
 * Formats a number with an Excel number-format pattern. A missing or `General`
 * pattern gives a plain number with thousands separators.
 */
export function formatValue(value: number | null | undefined, pattern?: string | null): string {
  if (value === null || value === undefined || !Number.isFinite(value)) return ''
  if (isGeneral(pattern)) return formatGeneral(value)
  const section = firstSection(pattern as string, value)
  if (isDatePattern(pattern)) return formatDate(value, section)
  const sections = (pattern as string).split(';').length
  return formatNumber(value, section, value < 0 && sections > 1)
}

const COMPACT_UNITS: Array<[number, string]> = [[1e12, 'T'], [1e9, 'B'], [1e6, 'M'], [1e3, 'K']]

/** 12,900 → "12.9K", 4,200,000 → "4.2M". Used on axes that reach five digits. */
export function formatCompact(value: number): string {
  if (!Number.isFinite(value)) return ''
  const abs = Math.abs(value)
  for (const [size, unit] of COMPACT_UNITS) {
    if (abs >= size) return `${Number((value / size).toPrecision(3))}${unit}`
  }
  return formatGeneral(value)
}

/**
 * Tick formatter for a value axis. With an explicit pattern the ticks follow it;
 * otherwise they are written in full below 10,000 and compact (10K, 2.5M) once
 * the axis reaches it, one style per axis.
 */
export function axisFormatter(pattern: string | null | undefined, maxAbs: number): (value: number) => string {
  if (!isGeneral(pattern)) return (value) => formatValue(value, pattern)
  if (maxAbs >= 10_000) return (value) => formatCompact(value)
  return (value) => formatGeneral(value)
}
