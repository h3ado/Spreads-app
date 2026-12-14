/**
 * Table renames inside DAX measure text. Pure.
 */
import { DAX_KEYWORDS } from './functions'
import { type Token, tableRef, tokenize } from './parser'

/**
 * `Old[Column]`, `'Old'[Column]` and `Old` as a table argument (COUNTROWS(Old)) become
 * the new name, quoted when it needs quotes. Strings, comments and function names are
 * left alone. Text that does not tokenize is returned unchanged.
 */
export function renameTableInDax(expression: string, oldName: string, newName: string): string {
  let tokens: Token[]
  try {
    tokens = tokenize(expression)
  } catch {
    return expression
  }
  const old = oldName.toLowerCase()
  const meaningful = tokens.filter((token) => token.kind !== 'space' && token.kind !== 'comment')
  let out = ''
  let last = 0
  meaningful.forEach((token, i) => {
    const next = meaningful[i + 1]
    const named = (token.kind === 'table' || token.kind === 'word') && token.text.toLowerCase() === old
    // A word followed by "(" is a function, not a table.
    if (!named || (token.kind === 'word' && next?.kind === 'op' && next.text === '(')) return
    // DATEADD's interval words stay what they are unless a column follows.
    if (token.kind === 'word' && (DAX_KEYWORDS as readonly string[]).includes(token.text.toUpperCase()) && next?.kind !== 'col') return
    out += expression.slice(last, token.at) + tableRef(newName)
    last = token.end
  })
  return out + expression.slice(last)
}
