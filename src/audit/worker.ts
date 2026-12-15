/**
 * Publishes the audit engine (engine.ts) on Univer's RPC channel.
 * `installAuditWorker` is called from the formula worker (src/univer/worker.ts);
 * `connectAuditEngine` is what the UI thread (or a test) calls to reach it.
 *
 * No DOM or UI imports here: this file is part of the worker bundle.
 */
import type { Injector } from '@univerjs/presets'
import { IRPCChannelService, fromModule, toModule } from '@univerjs/rpc'
import { type AuditEngine, createAuditEngine } from './engine'

const CHANNEL = 'spreadsheet-app.audit.engine'

interface HasInjector {
  _injector: Injector
}

/** Worker side. Safe to call before the formula services exist: the engine is built on first use. */
export function installAuditWorker(univerAPI: unknown): void {
  const injector = (univerAPI as HasInjector)._injector
  let engine: AuditEngine | null = null
  const get = () => (engine ??= createAuditEngine(injector))
  const module: AuditEngine = {
    trace: (request) => get().trace(request),
    formulasIn: (request) => get().formulasIn(request),
    stats: (request) => get().stats(request),
    evaluate: (request) => get().evaluate(request),
    modelCheck: (request) => get().modelCheck(request),
    integrityCheck: (request) => get().integrityCheck(request),
    modelMap: (request) => get().modelMap(request),
    traceTree: (request) => get().traceTree(request),
  }
  injector.get(IRPCChannelService).registerChannel(CHANNEL, fromModule(module))
}

/**
 * The audit engine for this Univer instance: the formula worker's when formulas calculate
 * there, otherwise one on this thread (tests, or an app set up without a worker).
 */
export function connectAuditEngine(injector: Injector): AuditEngine {
  if (injector.has(IRPCChannelService)) return toModule<AuditEngine>(injector.get(IRPCChannelService).requestChannel(CHANNEL))
  return createAuditEngine(injector)
}
