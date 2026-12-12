/**
 * Number formats between OpenDocument data styles (`number:number-style`,
 * `number:date-style`…) and Excel format codes (`#,##0.00`, `yyyy-mm-dd`).
 *
 * ODS spells a format out as elements: `<number:number number:decimal-places="2"
 * number:grouping="true"/>` is `#,##0.00`; `<number:year number:style="long"/>
 * <number:text>-</number:text><number:month number:style="long"/>` is `yyyy-mm`.
 * Only the common parts are translated; anything else is reported by the caller.
 */
import { attr, attrNS, children, text } from '../xlsx/xml'

export const NUMBER_NS = 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0'
const STYLE_NS = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'

export type DataStyleKind = 'number' | 'percentage' | 'currency' | 'date' | 'time' | 'boolean' | 'text'

export interface ParsedDataStyle {
  kind: DataStyleKind
  /** Excel format code. */
  pattern: string
}

const n = (el: Element, name: string) => attrNS(el, NUMBER_NS, name)

function numberPart(el: Element): string {
  const decimals = Number(n(el, 'decimal-places') ?? n(el, 'min-decimal-places') ?? 0)
  const minInteger = Number(n(el, 'min-integer-digits') ?? 1)
  const grouping = n(el, 'grouping') === 'true'
  let integer = minInteger > 0 ? '0'.repeat(minInteger) : '#'
  if (grouping) integer = integer.length >= 4 ? integer : `#,${'#'.repeat(Math.max(0, 3 - integer.length))}${integer}`
  const fraction = decimals > 0 ? `.${'0'.repeat(Math.min(decimals, 15))}` : ''
  return `${integer}${fraction}`
}

function quoteText(value: string): string {
  if (!value) return ''
  // Characters Excel shows as they are without quoting.
  if (/^[\s$\-+/():,.%€£¥]+$/.test(value)) return value
  return `"${value.replace(/"/g, '\\"')}"`
}

/**
 * Translates one data style element (`number:number-style`, `number:date-style`…)
 * to an Excel format code. `maps` resolves `style:map` targets (the negative or
 * other sections of a format) by style name.
 */
export function parseDataStyle(el: Element, maps?: Map<string, Element>): ParsedDataStyle | null {
  const local = el.localName
  const kind: DataStyleKind | null = local === 'number-style' ? 'number'
    : local === 'percentage-style' ? 'percentage'
      : local === 'currency-style' ? 'currency'
        : local === 'date-style' ? 'date'
          : local === 'time-style' ? 'time'
            : local === 'boolean-style' ? 'boolean'
              : local === 'text-style' ? 'text' : null
  if (!kind) return null
  let pattern = ''
  for (const part of children(el)) {
    const long = n(part, 'style') === 'long'
    switch (part.localName) {
      case 'number':
        pattern += numberPart(part)
        break
      case 'scientific-number': {
        const decimals = Number(n(part, 'decimal-places') ?? 2)
        pattern += `0${decimals ? `.${'0'.repeat(decimals)}` : ''}E+${'0'.repeat(Number(n(part, 'min-exponent-digits') ?? 2))}`
        break
      }
      case 'fraction':
        pattern += `# ${'?'.repeat(Number(n(part, 'min-numerator-digits') ?? 1))}/${'?'.repeat(Number(n(part, 'min-denominator-digits') ?? 1))}`
        break
      case 'currency-symbol':
        pattern += quoteText(text(part)) || '$'
        break
      case 'text':
        pattern += quoteText(text(part))
        break
      case 'text-content':
        pattern += '@'
        break
      case 'boolean':
        pattern += '"TRUE";"TRUE";"FALSE"'
        break
      case 'year':
        pattern += long ? 'yyyy' : 'yy'
        break
      case 'month':
        pattern += n(part, 'textual') === 'true' ? (long ? 'mmmm' : 'mmm') : long ? 'mm' : 'm'
        break
      case 'day':
        pattern += long ? 'dd' : 'd'
        break
      case 'day-of-week':
        pattern += long ? 'dddd' : 'ddd'
        break
      case 'hours':
        pattern += long ? 'hh' : 'h'
        break
      case 'minutes':
        pattern += long ? 'mm' : 'm'
        break
      case 'seconds': {
        const decimals = Number(n(part, 'decimal-places') ?? 0)
        pattern += (long ? 'ss' : 's') + (decimals ? `.${'0'.repeat(decimals)}` : '')
        break
      }
      case 'am-pm':
        pattern += 'AM/PM'
        break
      case 'quarter':
        pattern += long ? '"Q"q' : 'q'
        break
      default:
        break
    }
  }
  if (kind === 'time' && attrNS(el, NUMBER_NS, 'truncate-on-overflow') === 'false') pattern = pattern.replace(/^(h+)/, '[$1]')
  // Colours and conditions of other sections (negative numbers in red…) arrive as style:map.
  const sections: string[] = []
  for (const map of children(el, 'map')) {
    const target = maps?.get(attrNS(map, STYLE_NS, 'apply-style-name') ?? '')
    const condition = attrNS(map, STYLE_NS, 'condition') ?? ''
    if (!target) continue
    const parsed = parseDataStyle(target, maps)
    if (parsed && /value\(\)\s*>=\s*0/.test(condition)) sections.push(parsed.pattern)
  }
  const color = children(el, 'text-properties')[0]
  const red = color && /^#ff0000$/i.test(attr(color, 'fo:color') ?? attrNS(color, 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0', 'color') ?? '')
  if (sections.length) pattern = `${sections[0]};${red ? '[Red]' : ''}${pattern.startsWith('-') ? pattern.slice(1) : pattern}`
  if (!pattern) return null
  return { kind, pattern }
}

// ------------------------------------------------------------------ export

const DATE_TOKEN = /yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|am\/pm|A\/P|"[^"]*"|\\.|[^ymdhsAa"\\]+/g

/** Whether an Excel format code shows a date or time. */
export function isDatePattern(pattern: string): boolean {
  const bare = pattern.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')
  return /[ymdhs]/i.test(bare) && !/[#0?]/.test(bare.replace(/s\.0+/i, 's'))
}

export function isTimeOnlyPattern(pattern: string): boolean {
  const bare = pattern.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')
  return isDatePattern(pattern) && !/[yd]/i.test(bare) && !/m{3,}/i.test(bare) && /h/i.test(bare)
}

function textElement(value: string): string {
  return value ? `<number:text>${escape(value)}</number:text>` : ''
}

function escape(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

/**
 * An Excel format code as an ODS data style element named `name`, or null when it
 * is "General" or cannot be translated (the caller reports it).
 */
export function dataStyleXml(name: string, pattern: string): { xml: string; kind: DataStyleKind } | null {
  const code = pattern.split(';')[0].replace(/\[(?:Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\d+)\]/gi, '').trim()
  if (!code || /^general$/i.test(code)) return null
  if (code === '@') return { kind: 'text', xml: `<number:text-style style:name="${name}"><number:text-content/></number:text-style>` }
  if (isDatePattern(code)) {
    const timeOnly = isTimeOnlyPattern(code)
    let body = ''
    const tokens = code.replace(/\[(h+)\]/i, '$1').match(DATE_TOKEN) ?? []
    // "m" after an hour or before a second means minutes.
    for (let i = 0; i < tokens.length; i++) {
      const token = tokens[i]
      const prev = tokens.slice(0, i).reverse().find((t) => /^[ymdhs]+$/i.test(t))
      const next = tokens.slice(i + 1).find((t) => /^[ymdhs]+$/i.test(t))
      const minute = /^m{1,2}$/i.test(token) && ((prev && /^h/i.test(prev)) || (next && /^s/i.test(next)))
      const lower = token.toLowerCase()
      if (minute) body += `<number:minutes${token.length === 2 ? ' number:style="long"' : ''}/>`
      else if (lower === 'yyyy') body += '<number:year number:style="long"/>'
      else if (lower === 'yy') body += '<number:year/>'
      else if (lower === 'mmmm') body += '<number:month number:style="long" number:textual="true"/>'
      else if (lower === 'mmm') body += '<number:month number:textual="true"/>'
      else if (lower === 'mm') body += '<number:month number:style="long"/>'
      else if (lower === 'm') body += '<number:month/>'
      else if (lower === 'dddd') body += '<number:day-of-week number:style="long"/>'
      else if (lower === 'ddd') body += '<number:day-of-week/>'
      else if (lower === 'dd') body += '<number:day number:style="long"/>'
      else if (lower === 'd') body += '<number:day/>'
      else if (lower === 'hh') body += '<number:hours number:style="long"/>'
      else if (lower === 'h') body += '<number:hours/>'
      else if (lower === 'ss') body += '<number:seconds number:style="long"/>'
      else if (lower === 's') body += '<number:seconds/>'
      else if (lower === 'am/pm' || lower === 'a/p') body += '<number:am-pm/>'
      else if (token.startsWith('"')) body += textElement(token.slice(1, -1))
      else if (token.startsWith('\\')) body += textElement(token.slice(1))
      else body += textElement(token.replace(/\\(.)/g, '$1'))
    }
    const tag = timeOnly ? 'number:time-style' : 'number:date-style'
    const overflow = timeOnly && /^\[h/i.test(code) ? ' number:truncate-on-overflow="false"' : ''
    return { kind: timeOnly ? 'time' : 'date', xml: `<${tag} style:name="${name}"${overflow}>${body}</${tag}>` }
  }
  const number = /([#0?,]*0[#0?,]*|#[#,]*)(?:\.(0+|#+))?/.exec(code)
  if (!number) return null
  const decimals = number[2]?.length ?? 0
  const grouping = number[1].includes(',')
  const minInteger = (number[1].replace(/[^0]/g, '') || '').length
  const numberXml = `<number:number number:decimal-places="${decimals}" number:min-decimal-places="${decimals}" number:min-integer-digits="${minInteger}"${grouping ? ' number:grouping="true"' : ''}/>`
  const before = code.slice(0, number.index).replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_.|\*./g, '')
  const after = code.slice(number.index + number[0].length).replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_.|\*./g, '')
  if (/E[+-]/i.test(after)) {
    const exp = /E[+-](0+)/i.exec(after)
    return { kind: 'number', xml: `<number:number-style style:name="${name}"><number:scientific-number number:decimal-places="${decimals}" number:min-integer-digits="1" number:min-exponent-digits="${exp?.[1].length ?? 2}"/></number:number-style>` }
  }
  if (after.includes('%')) {
    return { kind: 'percentage', xml: `<number:percentage-style style:name="${name}">${textElement(before)}${numberXml}${textElement(after)}</number:percentage-style>` }
  }
  const currency = /[$€£¥]|\[\$[^\]]*\]/.exec(code)
  if (currency) {
    const symbol = currency[0].startsWith('[$') ? currency[0].slice(2, -1).split('-')[0] : currency[0]
    const pre = before.replace(/[$€£¥]|\[\$[^\]]*\]/g, '')
    const post = after.replace(/[$€£¥]|\[\$[^\]]*\]/g, '')
    const symbolXml = `<number:currency-symbol>${escape(symbol)}</number:currency-symbol>`
    const symbolFirst = currency.index < number.index
    return {
      kind: 'currency',
      xml: `<number:currency-style style:name="${name}">${symbolFirst ? symbolXml : ''}${textElement(pre)}${numberXml}${textElement(post)}${symbolFirst ? '' : symbolXml}</number:currency-style>`,
    }
  }
  return { kind: 'number', xml: `<number:number-style style:name="${name}">${textElement(before)}${numberXml}${textElement(after)}</number:number-style>` }
}
