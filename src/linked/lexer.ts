/**
 * Teaches Univer's reference updating about dot syntax (UI thread). Univer moves the
 * references in formulas when rows and columns are inserted or deleted, cells are
 * copied, cut or filled, and colours them in the formula editor, all from its lexer's
 * "sequence nodes"; this wraps that one method on the engine's lexer so `A2.Price` is
 * a reference followed by text (see `sequenceWithFields`). Relies on
 * `LexerTreeBuilder.sequenceNodesBuilder` of @univerjs/engine-formula 1.6.3.
 */
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import type { Injector } from '@univerjs/presets'
import { type SequenceNode, sequenceWithFields } from './rewrite'

const WRAPPED = Symbol.for('spreadsheet-app.linked-sequence-nodes')

/** Returns false when the lexer is not registered yet (call again later). */
export function wrapSequenceNodes(injector: Injector): boolean {
  let lexer: LexerTreeBuilder & { [WRAPPED]?: true }
  try {
    lexer = injector.get(LexerTreeBuilder)
  } catch {
    return false
  }
  if (lexer[WRAPPED]) return true
  Object.defineProperty(lexer, WRAPPED, { value: true })
  const original = lexer.sequenceNodesBuilder.bind(lexer)
  lexer.sequenceNodesBuilder = ((formula: string) => {
    if (typeof formula === 'string' && formula.includes('.')) {
      try {
        const nodes = sequenceWithFields(formula, (text) => original(text) as SequenceNode[] | undefined)
        if (nodes !== null) return nodes as ReturnType<typeof original>
      } catch {
        // Fall through to the lexer's own reading.
      }
    }
    return original(formula)
  }) as typeof lexer.sequenceNodesBuilder
  return true
}
