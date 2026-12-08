import type { BaseFunction, BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { builtin, isBuiltin, value } from './builtin'
import { cells, error, ErrorType, grid, scalar } from './helpers'

/**
 * BYROW, BYCOL, MAP, REDUCE and SCAN, extended to take a bare function name.
 * Excel lets a function stand in for a LAMBDA ("eta reduction"): BYROW(A1:C5,SUM)
 * means BYROW(A1:C5,LAMBDA(r,SUM(r))). Univer evaluates the bare name as an
 * unknown identifier and returns #NAME?. With a LAMBDA these behave exactly as
 * Univer's versions do; the code below runs only for a bare name.
 *
 * A bare name is syntax, not a value, so these read their arguments as syntax
 * nodes (`needsAstChildren`) and build the named function themselves.
 */

type AstNode = Parameters<BaseFunction['calculateAst']>[0][number]
type GetVariant = Parameters<BaseFunction['calculateAst']>[1]
type Callable = (...args: BaseValueObject[]) => BaseValueObject

const normaliseToken = (token: string) => token.trim().toUpperCase().replace(/^(_XLFN\.|_XLWS\.|_XLETA\.)+/, '')

/** The function a bare name refers to, or null when the argument is anything else (a LAMBDA, a value). */
function namedFunction(node: AstNode | undefined, getVariant: GetVariant): Callable | null {
  if (!node || node.getChildren().length > 0) return null
  const token = normaliseToken(node.getToken())
  if (!isBuiltin(token)) return null
  const variant = getVariant(node)
  if (variant && !variant.isReferenceObject() && (variant as BaseValueObject).isLambda()) return null
  const executor = new (builtin(token))(token)
  return (...args) => {
    const result = value(executor.calculate(...args))
    // A function used this way must come back with one value per call.
    return result.isArray() ? scalar(result) : result
  }
}

function variants(children: AstNode[], getVariant: GetVariant): BaseValueObject[] {
  return children.map((child) => getVariant(child)).filter((variant) => variant != null) as BaseValueObject[]
}

const asGrid = (variant: FunctionVariantType | null | undefined | void) => (variant ? cells(variant) : null)

export class ByRow extends builtin('BYROW') {
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant) {
    const fn = children.length === 2 ? namedFunction(children[1], getVariant) : null
    const rows = fn ? asGrid(getVariant(children[0])) : null
    if (!fn || !rows) return this.calculate(...variants(children, getVariant))
    return grid(rows.map((row) => [fn(grid([row]))]))
  }
}

export class ByCol extends builtin('BYCOL') {
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant) {
    const fn = children.length === 2 ? namedFunction(children[1], getVariant) : null
    const rows = fn ? asGrid(getVariant(children[0])) : null
    if (!fn || !rows) return this.calculate(...variants(children, getVariant))
    return grid([rows[0].map((_, c) => fn(grid(rows.map((row) => [row[c]]))))])
  }
}

export class MapFunction extends builtin('MAP') {
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant) {
    const fn = children.length >= 2 ? namedFunction(children[children.length - 1], getVariant) : null
    if (!fn) return this.calculate(...variants(children, getVariant))
    const inputs = children.slice(0, -1).map((child) => asGrid(getVariant(child)))
    if (inputs.some((input) => input === null)) return error(ErrorType.VALUE)
    const [first, ...rest] = inputs as BaseValueObject[][][]
    // Every array must have the first one's shape, as with a LAMBDA.
    if (rest.some((input) => input.length !== first.length || input[0].length !== first[0].length)) return error(ErrorType.VALUE)
    return grid(first.map((row, r) => row.map((cell, c) => fn(cell, ...rest.map((input) => input[r][c])))))
  }
}

export class Reduce extends builtin('REDUCE') {
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant) {
    const fn = children.length === 3 ? namedFunction(children[2], getVariant) : null
    const rows = fn ? asGrid(getVariant(children[1])) : null
    const initial = fn ? getVariant(children[0]) : null
    if (!fn || !rows || !initial) return this.calculate(...variants(children, getVariant))
    let accumulator = scalar(initial)
    for (const cell of rows.flat()) accumulator = fn(accumulator, cell)
    return accumulator
  }
}

export class Scan extends builtin('SCAN') {
  override needsAstChildren = true

  override calculateAst(children: AstNode[], getVariant: GetVariant) {
    const fn = children.length === 3 ? namedFunction(children[2], getVariant) : null
    const rows = fn ? asGrid(getVariant(children[1])) : null
    const initial = fn ? getVariant(children[0]) : null
    if (!fn || !rows || !initial) return this.calculate(...variants(children, getVariant))
    let accumulator = scalar(initial)
    return grid(rows.map((row) => row.map((cell) => (accumulator = fn(accumulator, cell)))))
  }
}
