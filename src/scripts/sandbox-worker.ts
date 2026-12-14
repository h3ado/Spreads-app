/**
 * Starts a script sandbox worker (src/scripts/script-sandbox.worker.ts): used for script
 * runs, the custom-function sandbox and every plugin (src/plugins), so they all get the same
 * lockdown and the same server-sent Content-Security-Policy (server/sandbox-csp.mjs).
 * `?network=1` asks the server for a policy that allows connections; without it the worker
 * cannot connect anywhere, even if the lockdown were bypassed.
 */
import sandboxUrl from './script-sandbox.worker.ts?worker&url'
import type { WorkerLike } from './runner'

export function createSandboxWorker({ allowNetwork }: { allowNetwork: boolean }): WorkerLike {
  const url = new URL(sandboxUrl, location.href)
  if (allowNetwork) url.searchParams.set('network', '1')
  return new Worker(url, { type: 'module', name: 'script-sandbox' }) as unknown as WorkerLike
}
