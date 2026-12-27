const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('pdfApp', {
  getInfo: () => ipcRenderer.invoke('app:get-info'),
  saveFile: (name, data) => ipcRenderer.invoke('file:save', { name, data }),
  checkUpdate: () => ipcRenderer.invoke('update:check'),
  installUpdate: (payload) => ipcRenderer.invoke('update:install', payload),
  onUpdateProgress: (callback) => ipcRenderer.on('update:progress', (_event, data) => callback(data))
});
