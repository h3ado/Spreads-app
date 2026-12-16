// Loan quick-calc: a directory example plugin for Spreadsheet App (docs/plugins.md).
// =LOANCALC.PAYMENT / TOTALINTEREST / BALANCE, and a panel that shows the payment, the total
// interest and the balance by year, and writes a full amortisation schedule at the active cell.

/** Level payment per period (like PMT, as a positive number). */
function payment(principal, annualRate, years, perYear) {
  const n = Math.round(years * perYear)
  if (!(principal > 0) || !(n > 0)) throw new Error('Principal and term must be positive.')
  const r = annualRate / perYear
  return r === 0 ? principal / n : principal * r / (1 - Math.pow(1 + r, -n))
}

function schedule(principal, annualRate, years, perYear) {
  const n = Math.round(years * perYear)
  const pay = payment(principal, annualRate, years, perYear)
  const r = annualRate / perYear
  const rows = []
  let balance = principal
  for (let k = 1; k <= n; k++) {
    const interest = balance * r
    const repaid = k === n ? balance : pay - interest
    balance = Math.max(0, balance - repaid)
    rows.push({ period: k, payment: k === n ? repaid + interest : pay, interest, principal: repaid, balance })
  }
  return rows
}

const num = (value, name) => {
  const n = Number(value)
  if (!Number.isFinite(n)) throw new Error(`${name} must be a number.`)
  return n
}
const cents = (n) => Math.round(n * 100) / 100

// =LOANCALC.PAYMENT(250000, 5%, 25, [12])
plugin.registerFunction('PAYMENT', (principal, rate, years, perYear) => cents(payment(num(principal, 'principal'), num(rate, 'rate'), num(years, 'years'), perYear == null ? 12 : num(perYear, 'periods per year'))))
// =LOANCALC.TOTALINTEREST(250000, 5%, 25, [12])
plugin.registerFunction('TOTALINTEREST', (principal, rate, years, perYear) => cents(schedule(num(principal, 'principal'), num(rate, 'rate'), num(years, 'years'), perYear == null ? 12 : num(perYear, 'periods per year')).reduce((s, row) => s + row.interest, 0)))
// =LOANCALC.BALANCE(250000, 5%, 25, 60, [12]): the balance after 60 payments.
plugin.registerFunction('BALANCE', (principal, rate, years, after, perYear) => {
  const rows = schedule(num(principal, 'principal'), num(rate, 'rate'), num(years, 'years'), perYear == null ? 12 : num(perYear, 'periods per year'))
  const k = Math.max(0, Math.min(rows.length, Math.floor(num(after, 'payments made'))))
  return cents(k === 0 ? num(principal, 'principal') : rows[k - 1].balance)
})

const money = (n) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })

function read(values) {
  const principal = typeof values.principal === 'number' && values.principal > 0 ? values.principal : 250000
  const rate = typeof values.rate === 'number' && values.rate >= 0 ? values.rate : 5
  const years = typeof values.years === 'number' && values.years > 0 ? Math.min(values.years, 50) : 25
  const perYear = values.frequency === 'quarterly' ? 4 : values.frequency === 'yearly' ? 1 : 12
  return { principal, rate, years, perYear, frequency: values.frequency === 'quarterly' || values.frequency === 'yearly' ? values.frequency : 'monthly' }
}

function panelUi(o, message) {
  const rows = schedule(o.principal, o.rate / 100, o.years, o.perYear)
  const totalInterest = rows.reduce((s, row) => s + row.interest, 0)
  const byYear = []
  for (let y = 1; y <= Math.ceil(rows.length / o.perYear); y++) byYear.push([`Y${y}`, cents(rows[Math.min(rows.length, y * o.perYear) - 1].balance)])
  return {
    body: [
      { type: 'row', children: [
        { type: 'number', id: 'principal', label: 'Amount', value: o.principal, min: 1 },
        { type: 'number', id: 'rate', label: 'Rate % a year', value: o.rate, min: 0, max: 100, step: 0.05 },
      ] },
      { type: 'row', children: [
        { type: 'number', id: 'years', label: 'Years', value: o.years, min: 1, max: 50 },
        { type: 'select', id: 'frequency', label: 'Payments', value: o.frequency, options: [{ value: 'monthly', label: 'Monthly' }, { value: 'quarterly', label: 'Quarterly' }, { value: 'yearly', label: 'Yearly' }] },
      ] },
      { type: 'button', id: 'calc', label: 'Calculate' },
      { type: 'table', caption: 'Summary', columns: ['Item', 'Amount'], rows: [['Payment', money(rows[0].payment)], ['Number of payments', rows.length], ['Total interest', money(totalInterest)], ['Total paid', money(o.principal + totalInterest)]] },
      { type: 'chart', chartType: 'line', title: 'Balance at the end of each year', data: [['Year', 'Balance'], ...byYear.slice(0, 50)] },
      { type: 'button', id: 'insert', label: 'Insert schedule at the active cell', variant: 'primary' },
      ...(message ? [{ type: 'text', text: message.text, tone: message.tone }] : []),
    ],
  }
}

async function insertSchedule(workbook, o) {
  const rows = schedule(o.principal, o.rate / 100, o.years, o.perYear)
  const table = [['Period', 'Payment', 'Interest', 'Principal', 'Balance'], ...rows.map((r) => [r.period, cents(r.payment), cents(r.interest), cents(r.principal), cents(r.balance)])]
  const start = workbook.getActiveCell()
  const target = start.getResizedRange(table.length - 1, 4)
  await target.setValues(table)
  await start.getResizedRange(0, 4).setFormat({ bold: true })
  await start.getOffsetRange(1, 1).getResizedRange(table.length - 2, 3).setFormat({ numberFormat: '#,##0.00' })
  return { text: `Schedule of ${rows.length} payments written to ${await target.getAddress()}.`, tone: 'success' }
}

plugin.onPanel('loan', {
  open: async ({ panel }) => panel.show(panelUi(read({}))),
  event: async (event, { workbook, panel }) => {
    const o = read(event.values)
    const message = event.id === 'insert' ? await insertSchedule(workbook, o) : null
    panel.show(panelUi(o, message))
  },
})
