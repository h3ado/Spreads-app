/**
 * Entry point of the script sandbox worker (see src/scripts/sandbox.ts for
 * what makes it a sandbox). One worker per script run; one long-lived worker
 * for custom functions. The file name matters: the dev and production servers
 * give files named `script-sandbox*` their own Content-Security-Policy
 * (server/sandbox-csp.mjs).
 */
import type { MainToWorker, WorkerToMain } from './protocol'
import { startSandbox } from './worker-core'

const scope = self as unknown as DedicatedWorkerGlobalScope
// Keep the only way to talk to the page, then take it away from scripts.
const post = scope.postMessage.bind(scope) as (message: WorkerToMain) => void
const sandbox = startSandbox(scope as unknown as typeof globalThis, post)
scope.addEventListener('message', (event: MessageEvent<MainToWorker>) => sandbox.receive(event.data))
for (let o: object | null = scope; o; o = Object.getPrototypeOf(o)) {
  // If a browser does not let it go, scripts could post messages; those reach only the runner's protocol handler.
  if (Object.prototype.hasOwnProperty.call(o, 'postMessage')) Reflect.deleteProperty(o, 'postMessage')
}
post({ type: 'ready' })
