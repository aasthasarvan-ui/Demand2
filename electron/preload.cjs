const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('__GD_ELECTRON_RUNTIME__', {
  isElectron: true,
  platform: process.platform,
  pickWatchFolder: () => ipcRenderer.invoke('gd-watch:pick-folder'),
  scanWatchFolder: (folderPath) => ipcRenderer.invoke('gd-watch:scan-folder', folderPath),
  readWatchFile: (folderPath, fileName) =>
    ipcRenderer.invoke('gd-watch:read-file', { folderPath, fileName }),
  saveWatchBackup: (folderPath, fileName, content) =>
    ipcRenderer.invoke('gd-watch:save-backup', { folderPath, fileName, content }),
});
