import type { FUniver, Injector } from '@univerjs/presets'
import { warnOnce } from './log'
import { installParseCache } from './parse-cache'

/**
 * Recalculation speed-ups for the formula engine (docs/recalc-performance.md).
 *
 * Each patch wraps or adjusts one engine service through the injector, in the
 * style of engine-guard.ts and rewrite-install.ts, and checks at install time
 * that every engine member it relies on exists with the expected shape. When a
 * check fails it logs once and leaves the stock behaviour in place: a missing
 * speed-up must never cost a correct result.
 *
 * They rely on internals of `@univerjs/engine-formula` 1.6.3 (listed in each
 * file). Re-run tests/perf and tests/parity before upgrading Univer.
 */

type Patch = (injector: Injector) => boolean

const PATCHES: Array<[string, Patch]> = [['parse cache', installParseCache]]

/** Installs every patch on the engine behind `univerAPI` (the thread that calculates). Safe to call more than once. */
export function installRecalcPerf(univerAPI: FUniver): void {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  const pending = new Map(PATCHES)
  const install = () => {
    for (const [name, patch] of pending) {
      try {
        if (patch(injector)) pending.delete(name)
      } catch (error) {
        // The formula services are not registered yet on this thread; the lifecycle hook below retries.
        if (!(error instanceof Error) || !/inject|dependency|not registered|identifier/i.test(error.message)) {
          pending.delete(name)
          warnOnce(name, error instanceof Error ? error.message : String(error))
        }
      }
    }
  }
  install()
  if (pending.size) univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, install)
}
