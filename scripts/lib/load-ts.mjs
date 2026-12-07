import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

/**
 * Loads this repo's TypeScript modules into a plain Node script, through Vite's
 * own transform, so scripts can use `src/` without a build step.
 * Packages from node_modules are imported natively, so a script and the loaded
 * module share one copy of the formula engine.
 */

export const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../..')

export async function createTsLoader() {
  const server = await createServer({
    root: repoRoot,
    configFile: false,
    logLevel: 'error',
    appType: 'custom',
    server: { middlewareMode: true, hmr: false, ws: false, watch: null },
    optimizeDeps: { noDiscovery: true, include: [] },
  })
  return {
    /** `path` is relative to the repository root, e.g. `src/functions/index.ts`. */
    load: (path) => server.ssrLoadModule(`/${path}`),
    close: () => server.close(),
  }
}
