// Runs before the page loads. It is the only bridge between the page and Node/Electron,
// so the page itself no longer needs Node access (see webPreferences in electron.js).
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('wsStore', {
  get: (key) => ipcRenderer.invoke('ws-store:get', key),
  set: (key, value) => ipcRenderer.invoke('ws-store:set', key, value),
});
