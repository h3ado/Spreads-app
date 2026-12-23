/** Ids and the few values the Home tab's items need at start-up (the longer lists are in ./data.ts). */
export const SET_HEADINGS = 'xl.mutation.set-headings'
export const SET_STYLE = 'sheet.command.set-style'
export const INSERT_FUNCTION = 'formula-ui.operation.insert-function'
/** Univer's TextDecoration.DOUBLE and HorizontalAlign.CENTER. */
export const DOUBLE = 10
/** Excel's double accounting underline, kept from xlsx (src/univer/accounting-underline.ts). */
export const DOUBLE_ACCOUNTING = 19
export const CENTER = 2

/** Home › Currency ▾: the symbol and its format (two decimals, none for the yen). */
export const CURRENCIES: ReadonlyArray<[key: string, label: string, format: string]> = [
  ['usd', '$ Dollar', '"$"#,##0.00'],
  ['gbp', '£ Pound', '"£"#,##0.00'],
  ['eur', '€ Euro', '"€"#,##0.00'],
  ['jpy', '¥ Yen', '"¥"#,##0'],
  ['chf', 'CHF Swiss Franc', '"CHF" #,##0.00'],
]

