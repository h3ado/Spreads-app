import { UniverSheetsCoreWorkerPreset } from '@univerjs/preset-sheets-core/worker'
import coreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { UniverSheetsFilterWorkerPreset } from '@univerjs/preset-sheets-filter/worker'
import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets'
import { installAuditWorker } from '../audit/worker'
import { formulaFunctions, installFormulaExtensions } from '../functions'
import { installWhatIfWorker } from '../whatif/worker'

// Formula engine instance that lives in a Web Worker.
// VITE_FAST_LOOKUPS=off (dev server env) registers Univer's own SUMIFS/XLOOKUP/… instead of src/functions/fast.
const customFunctions = formulaFunctions({ fast: import.meta.env.VITE_FAST_LOOKUPS !== 'off' })
const { univerAPI } = createUniver({
  locale: LocaleType.EN_US,
  locales: { [LocaleType.EN_US]: mergeLocales(coreEnUS) },
  presets: [UniverSheetsCoreWorkerPreset({ formula: { function: customFunctions } }), UniverSheetsFilterWorkerPreset()],
})

// VITE_RECALC_PERF=off (dev server env) leaves out the recalculation speed-ups, to time the stock engine.
installFormulaExtensions({ univerAPI, thread: 'worker', perf: import.meta.env.VITE_RECALC_PERF !== 'off' })
// What-if analysis evaluates trial inputs here, next to the engine, and answers the UI thread over RPC.
installWhatIfWorker(univerAPI)
// Formula auditing reads the engine's reference data here and evaluates sub-expressions for Evaluate Formula.
installAuditWorker(univerAPI)
