const { contextBridge, ipcRenderer, webUtils } = require('electron');
let filesListener;
let earlyFiles = [];
ipcRenderer.on('still:files', (_event, paths) => {
  if (filesListener) filesListener(paths);
  else earlyFiles.push(...paths);
});

contextBridge.exposeInMainWorld('still', {
  openFiles: () => ipcRenderer.invoke('still:open-files'),
  readFile: (filePath) => ipcRenderer.invoke('still:read-file', filePath),
  loadState: () => ipcRenderer.invoke('still:load-state'),
  saveState: (state) => ipcRenderer.invoke('still:save-state', state),
  pathForFile: (file) => webUtils.getPathForFile(file),
  openExternal: (filePath) => ipcRenderer.invoke('still:open-external', filePath),
  openPowerPoint: (filePath) => ipcRenderer.invoke('still:open-powerpoint', filePath),
  openUrl: (url) => ipcRenderer.invoke('still:open-url', url),
  onFiles: (callback) => {
    filesListener = callback;
    if (earlyFiles.length) { const queued = [...new Set(earlyFiles)]; earlyFiles = []; callback(queued); }
    return () => { filesListener = null; };
  },
  platform: process.platform,
  version: process.versions.electron
});
