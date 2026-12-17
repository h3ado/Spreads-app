// Bridge for the Settings window only (electron/settings/settings.html). Five calls, each on its
// own `settings:*` channel; the workbook windows' preload (electron/preload.cjs) has none of them,
// and the main process answers only this window's top frame (core.isSettingsSender).
// get() returns booleans and non-secret values; secrets go one way, from here to the Keychain.
const { contextBridge, ipcRenderer } = require('electron')

contextBridge.exposeInMainWorld('spreadsSettings', {
  get: () => ipcRenderer.invoke('settings:get'),
  set: (field, value) => ipcRenderer.invoke('settings:set', { field, value }),
  clear: (field) => ipcRenderer.invoke('settings:clear', { field }),
  test: (field) => ipcRenderer.invoke('settings:test', { field }),
  /** General › Make Spreads the default app for .sheet files (the shell asks natively first). */
  makeDefault: () => ipcRenderer.invoke('settings:make-default'),
})
