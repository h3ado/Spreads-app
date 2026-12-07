// Bridge between the page and the desktop shell. The page gets these functions and nothing else.
const { contextBridge, ipcRenderer } = require('electron')

contextBridge.exposeInMainWorld('desktop', {
  openFile: () => ipcRenderer.invoke('file:open'),
  saveFileAs: (request) => ipcRenderer.invoke('file:save-as', request),
  saveFile: (request) => ipcRenderer.invoke('file:save', request),
  setDocumentState: (state) => ipcRenderer.send('document:state', state),
  onMenu: (listener) => {
    const handler = (_event, action) => listener(action)
    ipcRenderer.on('menu', handler)
    return () => ipcRenderer.removeListener('menu', handler)
  },
})
