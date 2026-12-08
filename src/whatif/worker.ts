/**
 * The what-if half that lives next to the formula engine. `installWhatIfWorker`
 * is called from the formula worker (src/univer/worker.ts) and publishes the
 * scratch evaluator on Univer's RPC channel; `connectScratchEngine` is what the
 * UI thread (or a test) calls to reach it.
 *
 * No DOM or UI imports here: this file is part of the worker bundle.
 */
import type { Injector } from '@univerjs/presets'
import { IRPCChannelService, fromModule, toModule } from '@univerjs/rpc'
import { createScratchEngine, type ScratchEngine } from './scratch'

const CHANNEL = 'spreadsheet-app.whatif.scratch'

interface HasInjector {
  _injector: Injector
}

/** Worker side. Safe to call before the formula services exist: the engine is built on first use. */
export function installWhatIfWorker(univerAPI: unknown): void {
  const injector = (univerAPI as HasInjector)._injector
  let engine: ScratchEngine | null = null
  const get = () => (engine ??= createScratchEngine(injector))
  const module: ScratchEngine = {
    run: (request) => get().run(request),
    depends: (request) => get().depends(request),
  }
  injector.get(IRPCChannelService).registerChannel(CHANNEL, fromModule(module))
}

/**
 * The scratch engine for this Univer instance: the formula worker's when formulas calculate
 * there, otherwise the engine on this thread (tests, or an app set up without a worker).
 */
export function connectScratchEngine(injector: Injector): ScratchEngine {
  if (injector.has(IRPCChannelService)) return toModule<ScratchEngine>(injector.get(IRPCChannelService).requestChannel(CHANNEL))
  return createScratchEngine(injector)
}
