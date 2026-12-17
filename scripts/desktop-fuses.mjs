// Electron fuses for the packed app (release:mac runs this after the packed checks; see
// scripts/release-mac.mjs). Fuses are switches compiled into the Electron binary; turning them off
// stops someone from using Spreads.app as a general Node runtime or debugging target:
//   RunAsNode off                              ELECTRON_RUN_AS_NODE=1 no longer turns it into node
//   EnableNodeOptionsEnvironmentVariable off   NODE_OPTIONS is ignored
//   EnableNodeCliInspectArguments off          --inspect / --inspect-brk are ignored
//   EnableEmbeddedAsarIntegrityValidation on   app.asar must match the hash in Info.plist
//   OnlyLoadAppFromAsar on                     no app/ folder next to it is loaded instead
// GrantFileProtocolExtraPrivileges and cookie encryption are left as they are (the Settings and
// help windows load file:// pages; cookie encryption would change the stored profile).
//
// The packed checks run BEFORE this: packed-deps-check needs RunAsNode and packed-smoke's Settings
// run drives the main process over --inspect. `packed-smoke --fused` then launches the fused app.
// The local server runs in an Electron utilityProcess, which needs neither fuse.
//
// Uses electron-builder's own copy of @electron/fuses (no extra dependency). Flipping the fuses
// changes the binary, so the app is ad-hoc signed again and verified.
//
// Usage: node scripts/desktop-fuses.mjs [--app <path.app>] [--check]   (--check only reads them)
import { spawnSync } from 'node:child_process'
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const argv = process.argv.slice(2)
const appIndex = argv.indexOf('--app')
const app = resolve(appIndex >= 0 ? argv[appIndex + 1] : join(root, 'release', 'mac-arm64', 'Spreads.app'))
const binary = join(app, 'Contents', 'MacOS', 'Spreads')

const fromBuilder = createRequire(createRequire(import.meta.url).resolve('app-builder-lib/package.json'))
const { flipFuses, getCurrentFuseWire, FuseVersion, FuseV1Options } = fromBuilder('@electron/fuses')

/** The wanted state of each fuse this script sets. */
export const WANTED = {
  RunAsNode: false,
  EnableNodeOptionsEnvironmentVariable: false,
  EnableNodeCliInspectArguments: false,
  EnableEmbeddedAsarIntegrityValidation: true,
  OnlyLoadAppFromAsar: true,
}

/** Which wanted fuses the binary does not have yet; [] when all are set. */
export async function fuseProblems(path = binary) {
  const wire = await getCurrentFuseWire(path)
  const ON = '1'.charCodeAt(0)
  return Object.entries(WANTED)
    .filter(([name, on]) => (wire[FuseV1Options[name]] === ON) !== on)
    .map(([name, on]) => `${name} should be ${on ? 'on' : 'off'}`)
}

function run(cmd, args) {
  const result = spawnSync(cmd, args, { stdio: 'inherit' })
  if (result.status !== 0) throw new Error(`${cmd} ${args.join(' ')} failed (${result.status ?? result.signal})`)
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  if (!argv.includes('--check')) {
    await flipFuses(binary, {
      version: FuseVersion.V1,
      resetAdHocDarwinSignature: true,
      [FuseV1Options.RunAsNode]: WANTED.RunAsNode,
      [FuseV1Options.EnableNodeOptionsEnvironmentVariable]: WANTED.EnableNodeOptionsEnvironmentVariable,
      [FuseV1Options.EnableNodeCliInspectArguments]: WANTED.EnableNodeCliInspectArguments,
      [FuseV1Options.EnableEmbeddedAsarIntegrityValidation]: WANTED.EnableEmbeddedAsarIntegrityValidation,
      [FuseV1Options.OnlyLoadAppFromAsar]: WANTED.OnlyLoadAppFromAsar,
    })
    // The whole bundle again, so `codesign --verify --deep --strict` (and install:mac) accept it.
    run('codesign', ['--force', '--deep', '-s', '-', app])
    run('codesign', ['--verify', '--deep', '--strict', app])
  }
  const problems = await fuseProblems()
  if (problems.length) {
    console.error(`desktop-fuses: ${problems.join('; ')}`)
    process.exit(1)
  }
  console.log(`desktop-fuses: ${Object.entries(WANTED).map(([k, v]) => `${k}=${v ? 'on' : 'off'}`).join(', ')}`)
}
