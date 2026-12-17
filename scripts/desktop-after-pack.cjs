// electron-builder `afterPack` hook (package.json `build.afterPack`), run before the ad-hoc
// signature: removes Electron's own demo app (default_app.asar), which comes along with the
// local Electron (`electronDist`) and is never loaded once the app has its app.asar.
const fs = require('node:fs')
const path = require('node:path')

/** @param {{ appOutDir: string, packager: { appInfo: { productFilename: string } } }} context */
exports.default = async function afterPack(context) {
  const resources = path.join(context.appOutDir, `${context.packager.appInfo.productFilename}.app`, 'Contents', 'Resources')
  fs.rmSync(path.join(resources, 'default_app.asar'), { force: true })
}
