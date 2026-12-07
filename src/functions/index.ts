import type { BaseFunction, IFunctionInfo, IFunctionNames } from '@univerjs/preset-sheets-core'
import type { Ctor, FUniver } from '@univerjs/presets'
import { installEngineGuard } from './engine-guard'

/**
 * Extension point for spreadsheet functions that the Univer core lacks or gets wrong.
 *
 * Formulas calculate in a Web Worker, so everything here is loaded twice:
 * once on the UI thread (src/univer/setup.ts) and once in the worker
 * (src/univer/worker.ts). Keep this module free of DOM and UI imports.
 *
 * Runtime imports come from `@univerjs/engine-formula` directly, not from the
 * `@univerjs/preset-sheets-core` barrel: the barrel also re-exports the UI
 * packages, which must not be pulled into the worker bundle.
 */

/** Function classes to register with the formula engine, on both threads. */
export const customFunctions: Array<[Ctor<BaseFunction>, IFunctionNames]> = []

/** Help text shown in formula autocomplete and the function picker (UI thread only). */
export const customFunctionDescriptions: IFunctionInfo[] = []

export interface FormulaExtensionContext {
  univerAPI: FUniver
  thread: 'main' | 'worker'
}

/** Runs once per thread after the engine starts, for anything that needs the live API. */
export function installFormulaExtensions({ univerAPI }: FormulaExtensionContext): void {
  // On both threads: the worker calculates cell formulas, but either side may evaluate one.
  installEngineGuard(univerAPI)
}
