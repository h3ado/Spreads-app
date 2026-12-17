#!/usr/bin/env node
// Writes build-info.json ({ commit, builtAt }) into a folder, for the desktop app's About panel
// (electron/main.cjs reads <app root>/build-info.json, else electron/build-info.json, else says
// "dev"). Meant for the packing step, after the stage is built and before electron-builder runs:
//   node scripts/desktop-build-info.mjs .desktop-stage
// The commit is `git rev-parse HEAD` (with "-dirty" when the work tree has changes); no network.
import { execFileSync } from 'node:child_process'
import { writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'

const dir = resolve(process.argv[2] ?? '.desktop-stage')
const git = (/** @type {string[]} */ args) => execFileSync('git', args, { encoding: 'utf8' }).trim()
let commit = 'dev'
try {
  commit = git(['rev-parse', 'HEAD'])
  if (git(['status', '--porcelain', '--untracked-files=no'])) commit += '-dirty'
} catch {
  // not a git checkout: the About panel says "dev build"
}
const info = { commit, builtAt: new Date().toISOString() }
writeFileSync(join(dir, 'build-info.json'), `${JSON.stringify(info, null, 2)}\n`)
console.log(`${join(dir, 'build-info.json')}: ${commit}`)
