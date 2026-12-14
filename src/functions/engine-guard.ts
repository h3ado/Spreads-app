import type { BaseFunction } from '@univerjs/engine-formula'
import type { FUniver, Injector } from '@univerjs/presets'
import {
  AsyncArrayObject,
  AsyncObject,
  ErrorType,
  ErrorValueObject,
  FormulaExecutedStateType,
  ICalculateFormulaService,
  IFunctionService,
  Interpreter,
  SetFormulaCalculationNotificationMutation,
} from '@univerjs/engine-formula'
import { ICommandService } from '@univerjs/presets'
import { recordError } from '../diagnostics'

/**
 * Keeps one bad formula from stopping every other formula.
 *
 * Univer 1.6.3 starts a calculation run, marks it "in progress", and clears that
 * mark only when the run reports completion. An exception thrown while a formula
 * is evaluated rejects the run before it reports anything, so the mark is never
 * cleared and no later edit is ever calculated (until the page is reloaded).
 * `=SWITCH()` does exactly that: SWITCH declares a minimum argument count but no
 * maximum, and the engine only checks the count when both are declared, so the
 * function runs with no arguments and dereferences `undefined`.
 *
 * Three layers, from most to least specific, so that a failure costs as little
 * as possible:
 *  1. every function executor: enforce its declared argument count, and turn an
 *     exception into `#VALUE!` for that call (so IFERROR and friends still work);
 *  2. the interpreter: an exception anywhere else in one formula's tree becomes
 *     `#VALUE!` in that one cell;
 *  3. the calculation run: if a run still fails, report it as finished so the
 *     next edit starts a new run instead of waiting forever.
 */

const GUARDED = Symbol.for('spreadsheet-app.formula-guard')

type Guardable = object & { [GUARDED]?: true }

function alreadyGuarded(target: Guardable): boolean {
  if (target[GUARDED]) return true
  Object.defineProperty(target, GUARDED, { value: true })
  return false
}

type GuardListener = (where: string, error: unknown) => void
const listeners = new Set<GuardListener>()

/**
 * Calls `listener` for every exception the guard absorbs (`where` is a function name,
 * `formula` or `calculation run`). Used by the fuzzer in scripts/formula-fuzz.mjs to
 * list the inputs that would have halted the stock engine. Returns an unsubscribe function.
 */
export function onGuardedError(listener: GuardListener): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

const reported = new Set<string>()

/** Logs each distinct engine failure once; a recalculation can hit the same one thousands of times. */
function report(where: string, error: unknown): void {
  for (const listener of listeners) listener(where, error)
  const message = error instanceof Error ? error.message : String(error)
  const key = `${where}: ${message}`
  if (reported.has(key) || reported.size > 200) return
  reported.add(key)
  console.warn(`[formula guard] ${key}`, error)
  // The local error log (src/diagnostics): each distinct failure once, like the warning above. The cell
  // already shows #VALUE!, so it does not count as news for the status hint (kind 'engine').
  recordError('engine', error, { prefix: `[formula guard] ${where}:` })
}

const valueError = () => ErrorValueObject.create(ErrorType.VALUE)

/** The engine skips this check when a function declares only one of the two bounds. */
function wrongArgumentCount(executor: BaseFunction, count: number): boolean {
  const { minParams, maxParams } = executor
  return (minParams !== -1 && count < minParams) || (maxParams !== -1 && count > maxParams)
}

/**
 * Wraps one function instance in place. Exported for tests.
 * The wrappers are instance properties, so they shadow the class methods without touching the library.
 */
export function guardExecutor<T extends BaseFunction>(executor: T): T {
  if (alreadyGuarded(executor as Guardable)) return executor
  const name = String(executor.name)

  const calculate = executor.calculate
  executor.calculate = function (this: BaseFunction, ...args) {
    if (wrongArgumentCount(this, args.length)) return ErrorValueObject.create(ErrorType.NA)
    try {
      const result = calculate.apply(this, args)
      // Async functions hand back a promise holder; a rejection there would escape the try block.
      if (result instanceof AsyncObject || result instanceof AsyncArrayObject) {
        const settled = (result.getValue() as Promise<ReturnType<typeof valueError>>).catch((error: unknown) => {
          report(name, error)
          return valueError()
        })
        return new AsyncObject(settled)
      }
      return result ?? valueError()
    } catch (error) {
      report(name, error)
      return valueError()
    }
  }

  const calculateAst = executor.calculateAst
  executor.calculateAst = function (this: BaseFunction, children, getVariant) {
    if (wrongArgumentCount(this, children.length)) return ErrorValueObject.create(ErrorType.NA)
    try {
      return calculateAst.call(this, children, getVariant) ?? valueError()
    } catch (error) {
      report(name, error)
      return valueError()
    }
  }

  // Functions registered as plain JavaScript callbacks (facade `registerFunction`).
  const calculateCustom = executor.calculateCustom
  executor.calculateCustom = function (this: BaseFunction, ...args) {
    try {
      const result = calculateCustom.apply(this, args)
      if (result instanceof Promise) {
        return result.catch((error: unknown) => {
          report(name, error)
          return ErrorType.VALUE
        })
      }
      return result
    } catch (error) {
      report(name, error)
      return ErrorType.VALUE
    }
  }

  return executor
}

function guardFunctionService(injector: Injector): void {
  const functionService = injector.get(IFunctionService)
  if (alreadyGuarded(functionService as Guardable)) return
  for (const executor of functionService.getExecutors().values()) guardExecutor(executor)
  // Built-in functions are registered when the first workbook loads, and custom ones can be
  // added at any time, so guard at the door rather than once.
  const registerExecutors = functionService.registerExecutors.bind(functionService)
  functionService.registerExecutors = (...executors) => registerExecutors(...executors.map(guardExecutor))
}

function guardInterpreter(injector: Injector): void {
  const interpreter = injector.get(Interpreter)
  if (alreadyGuarded(interpreter as Guardable)) return
  const execute = interpreter.execute.bind(interpreter)
  interpreter.execute = (nodeData) => {
    try {
      return execute(nodeData)
    } catch (error) {
      report('formula', error)
      return valueError()
    }
  }
  const executeAsync = interpreter.executeAsync.bind(interpreter)
  interpreter.executeAsync = async (nodeData) => {
    try {
      return await executeAsync(nodeData)
    } catch (error) {
      report('formula', error)
      return valueError()
    }
  }
}

function guardCalculationRun(injector: Injector): void {
  const service = injector.get(ICalculateFormulaService)
  if (alreadyGuarded(service as Guardable)) return
  const commandService = injector.get(ICommandService)
  const execute = service.execute.bind(service)
  service.execute = async (config) => {
    try {
      await execute(config)
    } catch (error) {
      report('calculation run', error)
      // Same notification the engine sends after a normal run; without it the next run never starts.
      await commandService.executeCommand(
        SetFormulaCalculationNotificationMutation.id,
        { functionsExecutedState: FormulaExecutedStateType.NOT_EXECUTED },
        { onlyLocal: true },
      )
    }
  }
}

/** Installs all three layers on the engine behind `univerAPI`. Safe to call more than once. */
export function installEngineGuard(univerAPI: FUniver): void {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  const install = () => {
    for (const guard of [guardFunctionService, guardInterpreter, guardCalculationRun]) {
      try {
        guard(injector)
      } catch {
        // The formula services are not registered yet on this thread; the lifecycle hook below retries.
      }
    }
  }
  install()
  univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, install)
}
