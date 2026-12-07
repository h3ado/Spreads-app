import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { repoRoot } from './load-ts.mjs'

const FUNCTIONS_DIR = join(repoRoot, 'node_modules/@univerjs/engine-formula/lib/types/functions')

/**
 * Function names Univer declares, read from its published type definitions
 * (`functions/<category>/function-names.d.ts`). Declared does not mean implemented.
 * @returns {{ name: string, category: string }[]}
 */
export function declaredUniverFunctions() {
  const out = []
  for (const category of readdirSync(FUNCTIONS_DIR, { withFileTypes: true })) {
    if (!category.isDirectory()) continue
    let source
    try {
      source = readFileSync(join(FUNCTIONS_DIR, category.name, 'function-names.d.ts'), 'utf8')
    } catch {
      continue
    }
    for (const match of source.matchAll(/^\s+[A-Z0-9_]+ = "([^"]+)"/gm)) out.push({ name: match[1], category: category.name })
  }
  return out
}

export function engineVersion() {
  return JSON.parse(readFileSync(join(repoRoot, 'node_modules/@univerjs/engine-formula/package.json'), 'utf8')).version
}
