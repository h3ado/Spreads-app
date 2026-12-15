/**
 * Formula text made digestible for Univer's parser, for constructs Excel
 * accepts and Univer 1.6.3 does not:
 *
 *  - the spill operator `A1#`, which Univer's parser reads but its interpreter
 *    answers with #VALUE! everywhere (the node is a stub). It becomes
 *    `ANCHORARRAY(A1)`, a function this repo registers (anchor-array.ts). That
 *    is also how Excel itself stores the operator in files.
 *  - a LAMBDA given a name by LET and then called (`LET(f,LAMBDA(a,a*2),f(5))`);
 *  - a LAMBDA called where it is written, when it needs names from an
 *    enclosing LET, returns another LAMBDA (currying), or returns an array to
 *    the function around it;
 *  - an inner LET or LAMBDA reusing a name of an outer one (shadowing);
 *  - a LAMBDA called with fewer arguments than it has parameters.
 *
 * The LAMBDA cases all come down to the same two textbook moves on the
 * expression tree: every bound name is first made unique (so nothing can be
 * captured by mistake), then calls of a known LAMBDA are replaced by its body
 * with the arguments put in place of the parameters, either directly (for an
 * argument that is a plain value or is used once) or through a LET (so an
 * argument is still evaluated once). Missing arguments are passed as empty
 * ones, which Univer accepts and ISOMITTED reports as omitted.
 *
 * Only the engine ever sees the result (see rewrite-install.ts): the cell keeps
 * the text the user typed, so display, editing, saving, copying, filling and
 * reference shifting on row and column inserts all work on the original.
 *
 * Pure: no engine, no DOM.
 */
import { type Node, parseFormula, tokenize } from '../audit/formula/parse'
import { type CellRange, parseRange } from '../io/a1'
import { rewriteExternalReferences } from '../links/refs'
import { rewriteDataSheetReferences } from '../bigsheet/rewrite'
import { type FormulaPosition, rewriteTableReferences } from '../tables/rewrite'
import { rewriteLinkedFields } from '../linked/rewrite'
import { rewriteScenarioFunctions } from '../finance/scenarios/rewrite'

type Term =
  /** Text passed through as it is: numbers, strings, references, array constants. */
  | { t: 'raw'; text: string }
  | { t: 'name'; name: string }
  | { t: 'call'; name: string; args: Array<Term | null> }
  | { t: 'invoke'; callee: Term; args: Array<Term | null> }
  | { t: 'unary'; op: string; x: Term }
  | { t: 'postfix'; op: string; x: Term }
  | { t: 'binary'; op: string; l: Term; r: Term }
  | { t: 'paren'; x: Term }

type Call = Extract<Term, { t: 'call' }>

/** Reductions allowed per formula. A LAMBDA can be made to call itself for ever; that formula is then left as written. */
const BUDGET = 2000
/** Rewritten text longer than this is not worth it (inlining can multiply the size of a formula). */
const MAX_LENGTH = 32_000

class GiveUp extends Error {}

function toTerm(node: Node): Term {
  switch (node.kind) {
    case 'name': return { t: 'name', name: node.text }
    case 'call': return { t: 'call', name: node.name, args: node.args.map((arg) => (arg ? toTerm(arg) : null)) }
    case 'invoke': return { t: 'invoke', callee: toTerm(node.callee), args: node.args.map((arg) => (arg ? toTerm(arg) : null)) }
    case 'unary': return { t: 'unary', op: node.op, x: toTerm(node.operand) }
    case 'postfix': return { t: 'postfix', op: node.op, x: toTerm(node.operand) }
    case 'binary': return { t: 'binary', op: node.op, l: toTerm(node.left), r: toTerm(node.right) }
    case 'paren': return { t: 'paren', x: toTerm(node.inner) }
    default: return { t: 'raw', text: node.text }
  }
}

function print(term: Term): string {
  const list = (args: Array<Term | null>) => args.map((arg) => (arg ? print(arg) : '')).join(',')
  switch (term.t) {
    case 'raw': return term.text
    case 'name': return term.name
    case 'call': return `${term.name}(${list(term.args)})`
    case 'invoke': return `${print(term.callee)}(${list(term.args)})`
    case 'unary': return `${term.op}${print(term.x)}`
    case 'postfix': return `${print(term.x)}${term.op}`
    case 'binary': return `${print(term.l)}${term.op}${print(term.r)}`
    case 'paren': return `(${print(term.x)})`
  }
}

const key = (name: string) => name.toLowerCase()
const isCall = (term: Term | null | undefined, name: string): term is Call => !!term && term.t === 'call' && term.name.toUpperCase() === name
const strip = (term: Term): Term => (term.t === 'paren' ? strip(term.x) : term)

/** `LET(n1,e1,…,body)` with names where names belong; null for anything else. */
function letParts(term: Term): { names: string[]; values: Term[]; body: Term } | null {
  if (!isCall(term, 'LET') || term.args.length < 3 || term.args.length % 2 === 0) return null
  const names: string[] = []
  const values: Term[] = []
  for (let i = 0; i + 1 < term.args.length; i += 2) {
    const name = term.args[i]
    const value = term.args[i + 1]
    if (!name || name.t !== 'name' || !value) return null
    names.push(name.name)
    values.push(value)
  }
  const body = term.args[term.args.length - 1]
  return body ? { names, values, body } : null
}

/** `LAMBDA(p1,…,body)`; null for anything else. */
function lambdaParts(term: Term): { params: string[]; body: Term } | null {
  if (!isCall(term, 'LAMBDA') || term.args.length < 1) return null
  const params: string[] = []
  for (const param of term.args.slice(0, -1)) {
    if (!param || param.t !== 'name') return null
    params.push(param.name)
  }
  const body = term.args[term.args.length - 1]
  return body ? { params, body } : null
}

const makeLet = (pairs: Array<[string, Term]>, body: Term): Term =>
  (pairs.length ? { t: 'call', name: 'LET', args: [...pairs.flatMap(([name, value]): Term[] => [{ t: 'name', name }, value]), body] } : { t: 'paren', x: body })

function mapChildren(term: Term, visit: (child: Term) => Term): Term {
  const each = (args: Array<Term | null>) => args.map((arg) => (arg ? visit(arg) : null))
  switch (term.t) {
    case 'call': return { ...term, args: each(term.args) }
    case 'invoke': return { ...term, callee: visit(term.callee), args: each(term.args) }
    case 'unary': case 'postfix': case 'paren': return { ...term, x: visit(term.x) }
    case 'binary': return { ...term, l: visit(term.l), r: visit(term.r) }
    default: return term
  }
}

interface Findings {
  /** Something the engine cannot do as written was seen. */
  needed: boolean
  counter: number
}

/**
 * Gives every name bound by a LET or a LAMBDA a name of its own, and notes whether the
 * formula has anything to rewrite at all. `scope` maps a name as written to its unique name.
 */
function rename(term: Term, scope: Map<string, string>, found: Findings): Term {
  const fresh = (name: string, into: Map<string, string>) => {
    // Shadowing: Univer's parser fails on a name bound twice on the way down.
    if (into.has(key(name))) found.needed = true
    const unique = `_xl${++found.counter}_${name}`
    into.set(key(name), unique)
    return unique
  }
  if (term.t === 'name') return scope.has(key(term.name)) ? { t: 'name', name: scope.get(key(term.name))! } : term
  if (term.t === 'invoke') {
    found.needed = true
    return mapChildren(term, (child) => rename(child, scope, found))
  }
  if (term.t !== 'call') return mapChildren(term, (child) => rename(child, scope, found))
  const bindings = letParts(term)
  if (bindings) {
    const inner = new Map(scope)
    const pairs: Array<[string, Term]> = []
    bindings.names.forEach((name, i) => {
      // A value sees the names before it, not its own.
      const value = rename(bindings.values[i], inner, found)
      pairs.push([fresh(name, inner), value])
    })
    return makeLet(pairs, rename(bindings.body, inner, found))
  }
  const lambda = lambdaParts(term)
  if (lambda) {
    const inner = new Map(scope)
    const params = lambda.params.map((param) => fresh(param, inner))
    return { t: 'call', name: term.name, args: [...params.map((name): Term => ({ t: 'name', name })), rename(lambda.body, inner, found)] }
  }
  // Calling a name that a LET or LAMBDA bound: the case Univer answers with #NAME?.
  const bound = scope.get(key(term.name))
  if (bound) found.needed = true
  return { ...term, name: bound ?? term.name, args: term.args.map((arg) => (arg ? rename(arg, scope, found) : null)) }
}

/** How often a (unique) name is used in a term, as a value or as the function of a call. */
function uses(term: Term | null, name: string): number {
  if (!term) return 0
  let count = 0
  const visit = (current: Term): Term => {
    if (current.t === 'name' && current.name === name) count++
    if (current.t === 'call' && current.name === name) count++
    return mapChildren(current, visit)
  }
  visit(term)
  return count
}

/** Whether a name is used inside a LAMBDA within the term (whose body may run any number of times). */
function usedInLambda(term: Term, name: string): boolean {
  let found = false
  const visit = (current: Term, inside: boolean): Term => {
    if (inside && ((current.t === 'name' || current.t === 'call') && current.name === name)) found = true
    return mapChildren(current, (child) => visit(child, inside || isCall(current, 'LAMBDA')))
  }
  visit(term, false)
  return found
}

/** The term with a (unique) name replaced by a value; a call of that name becomes a call of the value. */
function substitute(term: Term, name: string, value: Term): Term {
  if (term.t === 'name') return term.name === name ? value : term
  if (term.t === 'call' && term.name === name) {
    const args = term.args.map((arg) => (arg ? substitute(arg, name, value) : null))
    // Given another name, it is still a call by name; given a LAMBDA, a call of that LAMBDA.
    return value.t === 'name' ? { t: 'call', name: value.name, args } : { t: 'invoke', callee: value, args }
  }
  return mapChildren(term, (child) => substitute(child, name, value))
}

const isAtom = (term: Term): boolean => term.t === 'raw' || term.t === 'name' || (term.t === 'unary' && term.x.t === 'raw')

function reduce(term: Term, lambdas: Map<string, Term>, budget: { left: number }): Term {
  if (--budget.left < 0) throw new GiveUp()
  const again = (next: Term) => reduce(next, lambdas, budget)

  if (term.t === 'invoke') {
    let callee = strip(again(term.callee))
    if (callee.t === 'name' && lambdas.has(callee.name)) callee = lambdas.get(callee.name)!
    const args = term.args.map((arg) => (arg ? again(arg) : null))
    const lambda = lambdaParts(callee)
    if (lambda) {
      const { params } = lambda
      // More arguments than parameters is an error in Excel too; leave it for the engine to report.
      if (args.length > params.length) return { t: 'invoke', callee, args }
      if (args.length < params.length || args.some((arg) => arg === null)) {
        // Omitted arguments: Univer wants them written out as empty ones.
        return { t: 'invoke', callee, args: [...args, ...new Array<null>(params.length - args.length).fill(null)] }
      }
      let body = lambda.body
      const pairs: Array<[string, Term]> = []
      params.forEach((param, i) => {
        const arg = args[i]!
        const count = uses(body, param)
        // In place when that cannot evaluate the argument twice; otherwise bound once with LET.
        if (isAtom(arg) || lambdaParts(strip(arg)) || (count === 1 && !usedInLambda(body, param))) {
          body = substitute(body, param, isAtom(arg) ? arg : { t: 'paren', x: arg })
        } else pairs.push([param, arg])
      })
      // The body may now hold calls that can be reduced in turn: a parameter that was given a LAMBDA.
      return again(makeLet(pairs, body))
    }
    // Calling what a LET returns: call its body instead (names are unique, so the arguments are safe inside).
    const bindings = letParts(callee)
    if (bindings) {
      return again(makeLet(bindings.names.map((name, i): [string, Term] => [name, bindings.values[i]]), { t: 'invoke', callee: bindings.body, args }))
    }
    return { t: 'invoke', callee, args }
  }

  if (term.t === 'call') {
    const known = lambdas.get(term.name)
    if (known) return again({ t: 'invoke', callee: known, args: term.args })
    const bindings = letParts(term)
    if (bindings) {
      const local = new Map(lambdas)
      const pairs: Array<[string, Term]> = []
      bindings.names.forEach((name, i) => {
        const value = reduce(bindings.values[i], local, budget)
        if (lambdaParts(strip(value))) local.set(name, strip(value))
        pairs.push([name, value])
      })
      const body = reduce(bindings.body, local, budget)
      // A LAMBDA whose every call was replaced is no longer needed (and is one fewer thing for the engine to trip on).
      const kept = pairs.filter(([name, value], i) =>
        !lambdaParts(strip(value)) || uses(body, name) > 0 || pairs.slice(i + 1).some(([, later]) => uses(later, name) > 0))
      return makeLet(kept, body)
    }
  }
  return mapChildren(term, again)
}

const NEEDS_LAMBDA_REWRITE = /\b(?:LET|LAMBDA)\s*\(/i
const NEEDS_SPILL_REWRITE = /[A-Za-z0-9_$.']\s*#/

/** `A1#` -> `ANCHORARRAY(A1)`, for references and names. Text without the operator comes back unchanged. */
export function rewriteSpillOperator(formula: string): string {
  if (!NEEDS_SPILL_REWRITE.test(formula)) return formula
  const tokens = tokenize(formula)
  let out = ''
  let at = 0
  let changed = false
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    const next = tokens[i + 1]
    const anchored = (token.kind === 'ref' || token.kind === 'name') && next?.kind === 'op' && next.text === '#'
      // A name followed by `(` is a function; `SUM(...)#` is not something this handles.
      && tokens[i + 2]?.kind !== 'open'
    if (!anchored) continue
    out += `${formula.slice(at, token.start)}ANCHORARRAY(${token.text})`
    at = next.end
    i++
    changed = true
  }
  return changed ? out + formula.slice(at) : formula
}

/** The LAMBDA and LET rewrites described at the top of this file. Text that needs none comes back unchanged. */
export function rewriteLambdas(formula: string): string {
  if (!NEEDS_LAMBDA_REWRITE.test(formula)) return formula
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    // Not something this parser reads: the engine gets it as written and reports what it thinks.
    return formula
  }
  const found: Findings = { needed: false, counter: 0 }
  const renamed = rename(toTerm(root), new Map(), found)
  if (!found.needed) return formula
  try {
    const text = print(reduce(renamed, new Map(), { left: BUDGET }))
    return text.length > MAX_LENGTH ? formula : `${formula.startsWith('=') ? '=' : ''}${text}`
  } catch (error) {
    if (error instanceof GiveUp) return formula
    throw error
  }
}

const NEEDS_INTERSECTION_REWRITE = /[A-Za-z0-9$)]\s+[A-Za-z$'(]/

/** Sheet (lower-cased, '' when none) and cells of a plain reference node, or null for anything else. */
function plainRange(node: Node): { sheet: string; range: CellRange } | null {
  let text: string
  if (node.kind === 'ref') text = node.text
  else if (node.kind === 'binary' && node.op === ':' && node.left.kind === 'ref' && node.right.kind === 'ref') text = `${node.left.text}:${node.right.text}`
  else return null
  const bang = text.lastIndexOf('!')
  const sheet = bang < 0 ? '' : text.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()
  const range = parseRange(text.slice(bang + 1).replace(/\$/g, ''))
  return range ? { sheet, range } : null
}

/**
 * The intersection operator on two plain ranges that share no cell gives #NULL!
 * in Excel; Univer 1.6.3 answers #REF!. Only that case is rewritten (to the
 * error literal): intersections that do overlap, and anything that is not two
 * plain A1 ranges on the same sheet, go to the engine as written.
 */
export function rewriteIntersections(formula: string): string {
  if (!NEEDS_INTERSECTION_REWRITE.test(formula)) return formula
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    return formula
  }
  const spans: Array<[number, number]> = []
  const visit = (node: Node | null): void => {
    if (!node) return
    if (node.kind === 'binary' && node.op === ' ') {
      const a = plainRange(node.left)
      const b = plainRange(node.right)
      if (a && b && a.sheet === b.sheet) {
        const overlap = a.range.startRow <= b.range.endRow && b.range.startRow <= a.range.endRow
          && a.range.startColumn <= b.range.endColumn && b.range.startColumn <= a.range.endColumn
        if (!overlap) {
          spans.push([node.start, node.end])
          return
        }
      }
    }
    switch (node.kind) {
      case 'call': node.args.forEach(visit); break
      case 'invoke': visit(node.callee); node.args.forEach(visit); break
      case 'unary': case 'postfix': visit(node.operand); break
      case 'binary': visit(node.left); visit(node.right); break
      case 'paren': visit(node.inner); break
    }
  }
  visit(root)
  if (!spans.length) return formula
  let out = ''
  let at = 0
  for (const [start, end] of spans) {
    out += `${formula.slice(at, start)}#NULL!`
    at = end
  }
  return out + formula.slice(at)
}

/** What the engine is given in place of `formula`. The same text when nothing needs rewriting. */
export function rewriteForEngine(formula: string, at?: FormulaPosition): string {
  if (typeof formula !== 'string' || formula.length < 3) return formula
  // References to other workbooks first: they become calls (src/links/refs.ts) the later steps treat like any other.
  // Ranges on data sheets (src/bigsheet) become database calls before anything else looks at references.
  return rewriteLambdas(rewriteIntersections(rewriteSpillOperator(rewriteDataSheetReferences(rewriteExternalReferences(rewriteTableReferences(rewriteScenarioFunctions(rewriteLinkedFields(formula)), at))))))
}
