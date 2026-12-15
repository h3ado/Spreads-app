/**
 * OFX / QFX statements (OFX 1.x SGML, where leaf elements need no closing tag, and OFX 2.x
 * XML): the transactions (STMTTRN: TRNTYPE, DTPOSTED, TRNAMT, FITID, CHECKNUM, REFNUM, NAME
 * or PAYEE/NAME, MEMO) and the account (BANKID, ACCTID, ACCTTYPE, CURDEF, LEDGERBAL).
 *
 * The file is untrusted text. One linear scan over tags, never a DOM or recursion: nesting
 * depth cannot grow a stack, DOCTYPE/ENTITY declarations and processing instructions are
 * skipped (never expanded), only the five predefined entities and numeric character
 * references are decoded, control characters are dropped, and there are caps on the size,
 * the number of transactions and the length of every value. Pure.
 */

export const OFX_MAX_BYTES = 25 * 1024 * 1024
export const OFX_MAX_TRANSACTIONS = 200_000
const MAX_VALUE = 1000
const MAX_TAG = 64

export interface OfxTransaction {
  type: string
  /** yyyy-mm-dd, or '' when the date cannot be read. */
  date: string
  amount: string
  fitid: string
  checkNumber: string
  reference: string
  name: string
  memo: string
}

export interface OfxStatement {
  format: 'sgml' | 'xml'
  account: { bankId: string; accountId: string; type: string; currency: string }
  ledgerBalance: { amount: string; date: string } | null
  transactions: OfxTransaction[]
  warnings: string[]
}

/** Whether text looks like an OFX/QFX file. */
export function isOfx(text: string): boolean {
  const head = text.slice(0, 4096)
  return /OFXHEADER\s*:/i.test(head) || /<\?OFX\b/i.test(head) || /<OFX>/i.test(text.slice(0, 65536))
}

const ENTITY: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' }

/** Decodes the predefined entities and numeric references only; anything else stays as written. */
export function decodeText(raw: string): string {
  const out = raw.replace(/&(#x[0-9a-f]{1,6}|#[0-9]{1,7}|[a-z]{2,6});/gi, (whole, body: string) => {
    if (body[0] === '#') {
      const code = body[1] === 'x' || body[1] === 'X' ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10)
      if (!Number.isFinite(code) || code < 0x20 || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff) || (code >= 0x7f && code < 0xa0)) return ''
      return String.fromCodePoint(code)
    }
    return ENTITY[body.toLowerCase()] ?? whole
  })
  // eslint-disable-next-line no-control-regex
  return out.replace(/[\u0000-\u001F\u007F-\u009F‪-‮⁦-⁩]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, MAX_VALUE)
}

/** OFX date (YYYYMMDD[HHMMSS[.XXX]][[-5:EST]]) as yyyy-mm-dd, or ''. */
export function ofxDate(raw: string): string {
  const m = /^(\d{4})(\d{2})(\d{2})/.exec(raw.trim())
  if (!m) return ''
  const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])]
  if (mo < 1 || mo > 12 || d < 1 || d > 31 || y < 1900 || y > 2200) return ''
  const days = new Date(Date.UTC(y, mo, 0)).getUTCDate()
  return d > days ? '' : `${m[1]}-${m[2]}-${m[3]}`
}

const emptyTransaction = (): Record<string, string> => ({})

/** Parses a statement, or returns why it cannot. */
export function parseOfx(text: string): OfxStatement | string {
  if (text.length > OFX_MAX_BYTES) return `The file is larger than ${OFX_MAX_BYTES / 1024 / 1024} MB.`
  if (!isOfx(text)) return 'This is not an OFX or QFX file (no OFX header or <OFX> element).'
  const format: OfxStatement['format'] = /<\?xml|<\?OFX/i.test(text.slice(0, 4096)) ? 'xml' : 'sgml'
  const warnings: string[] = []
  const transactions: OfxTransaction[] = []
  const account = { bankId: '', accountId: '', type: '', currency: '' }
  let ledger: Record<string, string> | null = null
  let current: Record<string, string> | null = null
  /** Open aggregates we care about, innermost last (bounded: only a few names are tracked). */
  let inPayee = false
  let inLedger = false
  let truncated = false
  let i = text.indexOf('<')
  const n = text.length

  const finish = () => {
    if (!current) return
    if (transactions.length >= OFX_MAX_TRANSACTIONS) truncated = true
    else {
      transactions.push({
        type: current.TRNTYPE ?? '',
        date: ofxDate(current.DTPOSTED ?? current.DTUSER ?? ''),
        amount: current.TRNAMT ?? '',
        fitid: current.FITID ?? '',
        checkNumber: current.CHECKNUM ?? '',
        reference: current.REFNUM ?? '',
        name: current.NAME ?? current['PAYEE.NAME'] ?? '',
        memo: current.MEMO ?? '',
      })
    }
    current = null
  }

  while (i >= 0 && i < n) {
    // Declarations, comments, processing instructions and CDATA are skipped (never expanded).
    if (text.startsWith('<!--', i)) {
      const end = text.indexOf('-->', i + 4)
      i = end < 0 ? -1 : text.indexOf('<', end + 3)
      continue
    }
    if (text.startsWith('<![CDATA[', i)) {
      const end = text.indexOf(']]>', i + 9)
      i = end < 0 ? -1 : text.indexOf('<', end + 3)
      continue
    }
    if (text[i + 1] === '!' || text[i + 1] === '?') {
      const end = text.indexOf('>', i + 2)
      i = end < 0 ? -1 : text.indexOf('<', end + 1)
      continue
    }
    const close = text.indexOf('>', i + 1)
    if (close < 0) break
    const rawTag = text.slice(i + 1, close)
    const next = text.indexOf('<', close + 1)
    const valueEnd = next < 0 ? n : next
    if (rawTag.length > MAX_TAG || /[\s<"'=]/.test(rawTag.replace(/\/$/, ''))) {
      // Not a tag we read (attributes or junk): skip it.
      i = next
      continue
    }
    const closing = rawTag.startsWith('/')
    const tag = (closing ? rawTag.slice(1) : rawTag).replace(/\/$/, '').toUpperCase()
    if (closing) {
      if (tag === 'STMTTRN') finish()
      else if (tag === 'PAYEE') inPayee = false
      else if (tag === 'LEDGERBAL') inLedger = false
      else if (tag === 'BANKTRANLIST') finish()
      i = next
      continue
    }
    const value = decodeText(text.slice(close + 1, Math.min(valueEnd, close + 1 + MAX_VALUE * 8)))
    switch (tag) {
      case 'STMTTRN':
        finish()
        current = emptyTransaction()
        inPayee = false
        break
      case 'PAYEE': inPayee = true; break
      case 'LEDGERBAL':
        finish()
        inLedger = true
        ledger = {}
        break
      case 'BANKTRANLIST': case 'BANKACCTFROM': case 'CCACCTFROM': case 'STMTRS': case 'CCSTMTRS':
        finish()
        break
      default:
        if (!value) break
        if (current) {
          const key = inPayee && tag === 'NAME' ? 'PAYEE.NAME' : tag
          current[key] ??= value
        } else if (inLedger && ledger) ledger[tag] ??= value
        else if (tag === 'BANKID') account.bankId ||= value
        else if (tag === 'ACCTID') account.accountId ||= value
        else if (tag === 'ACCTTYPE') account.type ||= value
        else if (tag === 'CURDEF') account.currency ||= value
    }
    i = next
  }
  finish()
  if (truncated) warnings.push(`Only the first ${OFX_MAX_TRANSACTIONS.toLocaleString('en-US')} transactions were read.`)
  const undated = transactions.filter((t) => !t.date).length
  if (undated) warnings.push(`${undated} transaction${undated === 1 ? ' has' : 's have'} no readable date.`)
  if (!transactions.length) warnings.push('The file has no transactions (STMTTRN).')
  const ledgerBalance = ledger?.BALAMT ? { amount: ledger.BALAMT, date: ofxDate(ledger.DTASOF ?? '') } : null
  return { format, account, ledgerBalance, transactions, warnings }
}

/** The statement as rows for a data table (row 0 = column names). */
export function ofxRows(statement: OfxStatement): string[][] {
  const head = ['Date', 'Description', 'Amount', 'Memo', 'FITID', 'Type', 'Reference', 'Account']
  const account = statement.account.accountId
  return [head, ...statement.transactions.map((t) => [t.date, t.name || t.memo, t.amount, t.name ? t.memo : '', t.fitid, t.type, t.checkNumber || t.reference, account])]
}
