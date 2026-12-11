/**
 * Which spreadsheet functions the engine calculates, and a check of a formula the
 * assistant wrote against that list, so a proposal never puts a function the app
 * does not know (#NAME?) into the workbook.
 *
 * The list is read from the running engine (every registered function), minus the
 * ones this app deliberately leaves unsupported (src/functions/excel-functions.ts),
 * Univer's internal operator names and private helpers (`__XLINK`). Formulas are read
 * with the app's own formula parser (src/audit/formula/parse.ts), so a misspelt name,
 * a syntax error or an unknown function is caught before the user sees the proposal.
 */
import type { Injector } from '@univerjs/presets'
import { IFunctionService } from '@univerjs/engine-formula'
import { FormulaSyntaxError, type Node, parseFormula, walk } from '../../audit/formula/parse'
import { NOT_SUPPORTED } from '../../functions/excel-functions'

/** Univer's operator names: registered as functions, never typed by users. */
const INTERNAL = new Set(['COMPARE', 'DIVIDED', 'MINUS', 'MULTIPLY', 'PLUS', 'UNION', 'CUBE', 'ANCHORARRAY'])

const cache = new WeakMap<object, ReadonlySet<string>>()

/** Upper-case names of the functions a formula may call, sorted. Cached per engine. */
export function supportedFunctionNames(injector: Injector): ReadonlySet<string> {
  const known = cache.get(injector)
  if (known) return known
  let names: string[] = []
  try {
    names = [...injector.get(IFunctionService).getExecutors().keys()].map(String)
  } catch {
    names = []
  }
  const set = new Set(names
    .map((name) => name.toUpperCase())
    .filter((name) => !INTERNAL.has(name) && !name.startsWith('_') && !name.startsWith('.') && !(name in NOT_SUPPORTED))
    .sort())
  if (set.size) cache.set(injector, set)
  return set
}

export interface FormulaCheck {
  ok: boolean
  /** Functions called that the engine does not have. */
  unknown: string[]
  /** A syntax problem, in words. */
  syntax: string | null
}

/** Names a formula introduces itself: LET variables and LAMBDA parameters (callable when bound to a LAMBDA). */
function localNames(tree: Node): Set<string> {
  const names = new Set<string>()
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const fn = node.name.toUpperCase().replace(/^_XLFN\./, '').replace(/^_XLWS\./, '')
    if (fn === 'LET') {
      node.args.forEach((arg, i) => {
        if (i % 2 === 0 && i < node.args.length - 1 && arg?.kind === 'name') names.add(arg.text.toUpperCase())
      })
    } else if (fn === 'LAMBDA') {
      node.args.slice(0, -1).forEach((arg) => {
        if (arg?.kind === 'name') names.add(arg.text.toUpperCase())
      })
    }
  })
  return names
}

/**
 * Checks one formula (with or without its `=`): it must parse, and every function it
 * calls must be supported, a defined name (a named LAMBDA) or a LET/LAMBDA name.
 */
export function checkFormula(formula: string, supported: ReadonlySet<string>, definedNames: readonly string[] = []): FormulaCheck {
  const text = formula.trim().startsWith('=') ? formula.trim() : `=${formula.trim()}`
  let tree: Node
  try {
    tree = parseFormula(text)
  } catch (error) {
    return { ok: false, unknown: [], syntax: error instanceof FormulaSyntaxError || error instanceof Error ? error.message : 'The formula could not be read.' }
  }
  const local = localNames(tree)
  const defined = new Set(definedNames.map((name) => name.toUpperCase()))
  const unknown = new Set<string>()
  walk(tree, (node) => {
    if (node.kind !== 'call') return
    const name = node.name.toUpperCase().replace(/^_XLFN\./, '').replace(/^_XLWS\./, '')
    if (supported.has(name) || local.has(name) || defined.has(name)) return
    unknown.add(node.name)
  })
  return { ok: unknown.size === 0, unknown: [...unknown], syntax: null }
}

/** One line for a tool result or a proposal: what is wrong with the formula. */
export function describeCheck(check: FormulaCheck): string {
  if (check.syntax) return `Syntax error: ${check.syntax}`
  if (check.unknown.length) return `Unknown function${check.unknown.length > 1 ? 's' : ''} ${check.unknown.join(', ')}: this app does not calculate ${check.unknown.length > 1 ? 'them' : 'it'}. Use only supported functions.`
  return 'OK'
}
