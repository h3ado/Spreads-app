import vm from 'node:vm'
import type { MainToWorker, WorkerToMain } from '../../src/scripts/protocol'
import type { WorkerLike } from '../../src/scripts/runner'
import { startSandbox } from '../../src/scripts/worker-core'

export interface VmWorker extends WorkerLike {
  terminated: boolean
  /** The sandbox's global scope (a vm context). */
  scope: typeof globalThis
}

/**
 * The script sandbox running in a Node `vm` context instead of a Web Worker:
 * the same worker code (startSandbox, lockdown, the client), its own global
 * scope, messages passed asynchronously and structured-cloned as postMessage does.
 * `globals` are put in the context before lockdown (stand-ins for fetch etc.).
 */
export function vmWorker(globals: Record<string, unknown> = {}): VmWorker {
  const context = vm.createContext({ setTimeout, clearTimeout, setInterval, clearInterval, queueMicrotask, ...globals })
  const scope = vm.runInContext('globalThis', context) as typeof globalThis
  const listeners: Array<(event: MessageEvent<WorkerToMain>) => void> = []
  const worker: VmWorker = {
    terminated: false,
    scope,
    postMessage(message: MainToWorker) {
      if (worker.terminated) return
      const copy = structuredClone(message)
      setTimeout(() => !worker.terminated && sandbox.receive(copy), 0)
    },
    addEventListener(type: string, listener: (event: never) => void) {
      if (type === 'message') listeners.push(listener as (event: MessageEvent<WorkerToMain>) => void)
    },
    terminate() {
      worker.terminated = true
    },
  }
  const sandbox = startSandbox(scope, (message) => {
    if (worker.terminated) return
    const copy = structuredClone(message)
    setTimeout(() => {
      if (!worker.terminated) for (const l of listeners) l({ data: copy } as MessageEvent<WorkerToMain>)
    }, 0)
  })
  return worker
}
