/**
 * `SCENARIO()` and `SCENARIO.VALUE(input, [scenario])` as the engine sees them. The
 * scenario block's defined names (model.ts `BLOCK_NAMES`) are passed in as the first
 * arguments, so the engine knows the call depends on the selector and the values, and
 * recalculates it when either changes:
 *
 *   SCENARIO()                 -> __SCENARIO(Scenario_Active)
 *   SCENARIO.VALUE("Growth")   -> __SCENARIO.VALUE(Scenario_Active,Scenario_Names,Scenario_Inputs,Scenario_Values,"Growth")
 *
 * One of the engine-only rewrites chained in src/functions/rewrite.ts: the cell keeps the
 * text the user typed. Pure: no engine, no DOM; part of the worker bundle.
 */
import { tokenize } from '../../audit/formula/parse'
import { BLOCK_NAMES } from './model'

const MAY_HAVE = /SCENARIO/i
const PREFIX: Record<string, string> = {
  SCENARIO: `__SCENARIO(${BLOCK_NAMES.active}`,
  'SCENARIO.VALUE': `__SCENARIO.VALUE(${BLOCK_NAMES.active},${BLOCK_NAMES.names},${BLOCK_NAMES.inputs},${BLOCK_NAMES.values}`,
}

export function rewriteScenarioFunctions(formula: string): string {
  if (!MAY_HAVE.test(formula)) return formula
  const tokens = tokenize(formula)
  let out = ''
  let at = 0
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    if (token.kind !== 'name') continue
    const prefix = PREFIX[token.text.toUpperCase()]
    if (!prefix) continue
    let j = i + 1
    while (tokens[j]?.kind === 'space') j++
    if (tokens[j]?.kind !== 'open') continue
    let k = j + 1
    while (tokens[k]?.kind === 'space') k++
    const empty = tokens[k]?.kind === 'close'
    out += `${formula.slice(at, token.start)}${prefix}${empty ? '' : ','}`
    at = tokens[j].end
    i = j
  }
  return at ? out + formula.slice(at) : formula
}
