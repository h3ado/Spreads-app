// @ts-check
/**
 * "Make Spreads the default app for .sheet files" (the Home page, Settings › General).
 *
 * Runs only after the user clicks the button AND confirms the native dialog main.cjs shows.
 * Only the `.sheet` type is ever changed: `.xlsx`, `.csv` and the other types Spreads opens keep
 * their current default and get Spreads under Finder's "Open With" only. The extension is a
 * constant here, not a parameter, so no caller can widen it.
 *
 * How, without new dependencies and for an unsigned app:
 * 1. `lsregister -f <Spreads.app>` makes sure Launch Services knows this copy of the app and the
 *    document types it declares (a copy just dragged to /Applications may not be registered yet).
 * 2. `osascript -l JavaScript` calls Launch Services' LSSetDefaultRoleHandlerForContentType for
 *    the content type macOS gives `.sheet`, then reads the handler back with
 *    LSCopyDefaultRoleHandlerForContentType. Both are public CoreServices calls (deprecated but
 *    working, and the only synchronous ones); nothing is installed and no system file is edited.
 * If either step fails, or the read-back is not Spreads, the caller shows the Finder way:
 * select a .sheet file › Get Info › Open with › Spreads › Change All….
 *
 * Only the packed Spreads.app can be the default: a development run is Electron.app.
 */
const path = require('node:path')

/** The one type this ever changes. */
const EXTENSION = 'sheet'
const LSREGISTER = '/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister'
const OSASCRIPT = '/usr/bin/osascript'
/** kLSRolesAll */
const ROLES_ALL = 0xffffffff

const FINDER_STEPS = 'In Finder, select any .sheet file, choose File › Get Info (⌘I), pick Spreads under “Open with”, then click Change All….'

/**
 * The JavaScript for Automation script: sets (unless `readOnly`) and reads back the default
 * handler of the `.sheet` content type. Prints one JSON line.
 * @param {string} bundleId @param {{ readOnly?: boolean }} [options]
 */
function launchServicesScript(bundleId, options = {}) {
  if (!/^[A-Za-z0-9.-]+$/.test(bundleId)) throw new Error('bad bundle id')
  return [
    'ObjC.import("CoreServices");',
    `var uti = ObjC.castRefToObject($.UTTypeCreatePreferredIdentifierForTag($("public.filename-extension"), $(${JSON.stringify(EXTENSION)}), null)).js;`,
    options.readOnly ? 'var status = null;' : `var status = $.LSSetDefaultRoleHandlerForContentType($(uti), ${ROLES_ALL}, $(${JSON.stringify(bundleId)}));`,
    `var ref = $.LSCopyDefaultRoleHandlerForContentType($(uti), ${ROLES_ALL});`,
    'var handler = ""; try { handler = ObjC.castRefToObject(ref).js || "" } catch (e) {}',
    'JSON.stringify({ uti: uti, status: status, handler: handler });',
  ].join(' ')
}

/**
 * The .app bundle that holds an executable (…/Spreads.app/Contents/MacOS/Spreads), or null.
 * @param {string} exePath
 */
function bundleOf(exePath) {
  let dir = path.dirname(exePath)
  while (dir !== path.dirname(dir)) {
    if (dir.endsWith('.app')) return dir
    dir = path.dirname(dir)
  }
  return null
}

/**
 * What would run, or why nothing can.
 * @param {{ platform: string, packaged: boolean, exePath: string, bundleId: string }} env
 * @returns {{ ok: true, bundle: string, commands: Array<{ file: string, args: string[] }> } | { ok: false, reason: string }}
 */
function defaultAppPlan(env) {
  if (env.platform !== 'darwin') return { ok: false, reason: 'Only the Mac app can be made the default for .sheet files here. Use your system’s “Open with” settings.' }
  if (!env.packaged) return { ok: false, reason: `This is a development run, not the installed Spreads app, so it cannot be the default. ${FINDER_STEPS}` }
  const bundle = bundleOf(env.exePath)
  if (!bundle || path.basename(bundle) === 'Electron.app') return { ok: false, reason: `Spreads could not find its own app bundle. ${FINDER_STEPS}` }
  return {
    ok: true,
    bundle,
    commands: [
      { file: LSREGISTER, args: ['-f', bundle] },
      { file: OSASCRIPT, args: ['-l', 'JavaScript', '-e', launchServicesScript(env.bundleId)] },
    ],
  }
}

/**
 * Runs the plan with `run` (execFile, injected so tests never touch Launch Services) and reports.
 * @param {{ platform: string, packaged: boolean, exePath: string, bundleId: string }} env
 * @param {(file: string, args: string[]) => Promise<string>} run resolves with stdout
 * @returns {Promise<{ ok: boolean, message: string }>}
 */
async function makeDefaultForSheet(env, run) {
  const plan = defaultAppPlan(env)
  if (!plan.ok) return { ok: false, message: plan.reason }
  try {
    // Registering is best effort: an app Launch Services already knows needs nothing more.
    await run(plan.commands[0].file, plan.commands[0].args).catch(() => '')
    const out = await run(plan.commands[1].file, plan.commands[1].args)
    const line = out.trim().split('\n').pop() ?? ''
    const result = JSON.parse(line)
    if (result?.handler?.toLowerCase() === env.bundleId.toLowerCase()) return { ok: true, message: 'Spreads now opens .sheet files. Excel and CSV files keep their current app (use Open With for those).' }
    return { ok: false, message: `macOS did not accept the change. ${FINDER_STEPS}` }
  } catch {
    return { ok: false, message: `That did not work. ${FINDER_STEPS}` }
  }
}

module.exports = { EXTENSION, LSREGISTER, OSASCRIPT, FINDER_STEPS, launchServicesScript, bundleOf, defaultAppPlan, makeDefaultForSheet }
