import type { FUniver, Injector } from '@univerjs/presets'
import { BooleanValueObject, ErrorType, ErrorValueObject, Interpreter } from '@univerjs/engine-formula'

/**
 * IF with a text condition, as Excel does it: "TRUE" and "FALSE" (any case)
 * count as the logical values, any other text, the empty string included, is
 * #VALUE!.
 *
 * Univer 1.6.3 evaluates IF lazily inside its interpreter, and there picks the
 * branch by JavaScript truthiness of the condition: `IF("",1,2)` gives 2,
 * `IF("abc",1,2)` gives 1, and `IF("FALSE",1,2)` gives 1 as well. (Its IF
 * function class gets this right, but is only reached when the condition is a
 * range or an array.) The fix leaves that lazy evaluation alone and corrects
 * its answer in the one case it gets wrong: when the condition turned out to
 * be text. Conditions that are numbers, logicals, errors, references and
 * arrays are untouched, so nothing is evaluated twice for them.
 */

const WRAPPED = Symbol.for('spreadsheet-app.if-text')

interface ValueLike {
  isReferenceObject(): boolean
  isArray(): boolean
  isError(): boolean
  isString?(): boolean
  getValue(): unknown
}

interface NodeLike {
  getChildren(): NodeLike[]
  getValue(): ValueLike | null | undefined
  setValue(value: unknown): void
}

interface InterpreterInternals {
  _executeLazyIf(node: NodeLike, ...rest: unknown[]): boolean
  _executeLazyIfAsync(node: NodeLike, ...rest: unknown[]): Promise<boolean>
  _execute(node: NodeLike, ...rest: unknown[]): unknown
  _executeAsync(node: NodeLike, ...rest: unknown[]): Promise<unknown>
  _toLazyIfSelectedValue(value: unknown, node: NodeLike): unknown
  [WRAPPED]?: true
}

/** What to do about a text condition: nothing (the lazy pass was right), an error, or the other branch. */
function verdict(node: NodeLike): 'keep' | 'error' | 'else' {
  const condition = node.getChildren()[0]?.getValue()
  if (!condition || condition.isReferenceObject() || condition.isArray() || condition.isError() || !condition.isString?.()) return 'keep'
  const text = String(condition.getValue()).trim().toUpperCase()
  // Non-empty text is truthy, so "TRUE" already took the right branch.
  if (text === 'TRUE') return 'keep'
  return text === 'FALSE' ? 'else' : 'error'
}

function wrap(injector: Injector): void {
  const interpreter = injector.get(Interpreter) as unknown as InterpreterInternals
  if (interpreter[WRAPPED] || typeof interpreter._executeLazyIf !== 'function' || typeof interpreter._toLazyIfSelectedValue !== 'function') return
  Object.defineProperty(interpreter, WRAPPED, { value: true })
  const valueError = () => ErrorValueObject.create(ErrorType.VALUE)

  const lazy = interpreter._executeLazyIf
  interpreter._executeLazyIf = function (node, ...rest) {
    const handled = lazy.call(this, node, ...rest)
    if (!handled) return handled
    const what = verdict(node)
    if (what === 'error') node.setValue(valueError())
    else if (what === 'else') {
      const otherwise = node.getChildren()[2]
      if (!otherwise) node.setValue(BooleanValueObject.create(false))
      else {
        this._execute(otherwise, ...rest)
        node.setValue(this._toLazyIfSelectedValue(otherwise.getValue(), node))
      }
    }
    return handled
  }

  const lazyAsync = interpreter._executeLazyIfAsync
  interpreter._executeLazyIfAsync = async function (node, ...rest) {
    const handled = await lazyAsync.call(this, node, ...rest)
    if (!handled) return handled
    const what = verdict(node)
    if (what === 'error') node.setValue(valueError())
    else if (what === 'else') {
      const otherwise = node.getChildren()[2]
      if (!otherwise) node.setValue(BooleanValueObject.create(false))
      else {
        await this._executeAsync(otherwise, ...rest)
        node.setValue(this._toLazyIfSelectedValue(otherwise.getValue(), node))
      }
    }
    return handled
  }
}

/** Installs the correction on the engine behind `univerAPI`. Safe to call more than once. */
export function installIfTextCondition(univerAPI: FUniver): void {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  const install = () => {
    try {
      wrap(injector)
    } catch {
      // The interpreter is not registered yet on this thread; the lifecycle hook below retries.
    }
  }
  install()
  univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, install)
}
