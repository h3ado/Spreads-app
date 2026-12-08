import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { ALL_IMPLEMENTED_FUNCTIONS, BaseFunction } from '@univerjs/engine-formula'
import { cells, grid } from './helpers'

/**
 * Univer's own implementation of a function, so a correction can extend it:
 *
 *   export class Dollar extends builtin('DOLLAR') {
 *     override calculate(...args) { return fix(super.calculate(...args)) }
 *   }
 *
 * The subclass inherits everything Univer's version declares (argument counts, whether
 * it wants references, locale...) and changes only what differs from Excel. Registering
 * it under the same name in index.ts replaces Univer's executor.
 *
 * Throws while the module loads if Univer drops the function, so an engine upgrade
 * that invalidates a correction fails at startup and in tests rather than silently.
 */
export function builtin(name: string): typeof BaseFunction {
  const entry = ALL_IMPLEMENTED_FUNCTIONS.find(([, registered]) => registered === name)
  if (!entry) throw new Error(`Univer does not implement ${name}; the correction for it in src/functions needs revisiting.`)
  return entry[0] as unknown as typeof BaseFunction
}

/** Whether Univer implements a function of this name. */
export function isBuiltin(name: string): boolean {
  return ALL_IMPLEMENTED_FUNCTIONS.some(([, registered]) => registered === name)
}

/** What a built-in returned, as a value (built-ins used here never return references or promises). */
export const value = (result: unknown): BaseValueObject => result as BaseValueObject

/** Applies `fn` to a scalar result, or to every cell of an array result. */
export function mapResult(result: unknown, fn: (cell: BaseValueObject) => BaseValueObject): BaseValueObject {
  const object = value(result)
  if (!object.isArray()) return fn(object)
  return grid(cells(object as FunctionVariantType).map((row) => row.map(fn)))
}
