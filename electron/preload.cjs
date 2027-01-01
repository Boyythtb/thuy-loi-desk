const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('thuyLoiDesktop', {
  isDesktop: true,
  platform: process.platform,
  pickFiles: (filters) => ipcRenderer.invoke('native-pick-files', filters),
  pickFolder: () => ipcRenderer.invoke('native-pick-folder'),
  convert: (payload) => ipcRenderer.invoke('native-convert', payload),
  extractCadInfo: (payload) => ipcRenderer.invoke('cad-extract-info', payload),
  probeEngines: () => ipcRenderer.invoke('native-probe-engines'),
  showInFolder: (targetPath) => ipcRenderer.invoke('native-show-in-folder', targetPath),
  wifiStart: (saveDir) => ipcRenderer.invoke('wifi-start', saveDir),
  wifiStop: () => ipcRenderer.invoke('wifi-stop'),
  wifiStatus: () => ipcRenderer.invoke('wifi-status'),
  wifiSharePcFiles: (paths) => ipcRenderer.invoke('wifi-share-pc-files', paths),
  showNotification: (title, body, targetModule) =>
    ipcRenderer.invoke('native-notify', { title, body, targetModule }),
  onNavigateModule: (callback) => {
    const listener = (_event, moduleId) => callback(moduleId);
    ipcRenderer.on('navigate-module', listener);
    return () => ipcRenderer.removeListener('navigate-module', listener);
  },
  getSystemSettings: () => ipcRenderer.invoke('sys-get-settings'),
  setAutoStart: (enabled) => ipcRenderer.invoke('sys-set-autostart', enabled),
  diskGetDrives: () => ipcRenderer.invoke('disk-get-drives'),
  diskScanJunk: () => ipcRenderer.invoke('disk-scan-junk'),
  diskCleanJunk: (ids) => ipcRenderer.invoke('disk-clean-junk', ids),
  diskScanLargeFiles: (driveLetter, minMB) =>
    ipcRenderer.invoke('disk-scan-large', { driveLetter, minMB }),
  getAppVersion: () => ipcRenderer.invoke('app-get-version'),
  checkForUpdates: () => ipcRenderer.invoke('updater-check'),
  downloadUpdate: () => ipcRenderer.invoke('updater-download'),
  installUpdateNow: () => ipcRenderer.invoke('updater-install'),
  onUpdateState: (callback) => {
    const listener = (_event, state) => callback(state);
    ipcRenderer.on('updater-state', listener);
    return () => ipcRenderer.removeListener('updater-state', listener);
  },
  retryEngineSetup: () => ipcRenderer.invoke('engine-retry-setup'),
  onEngineSetupState: (callback) => {
    const listener = (_event, state) => callback(state);
    ipcRenderer.on('engine-setup-state', listener);
    return () => ipcRenderer.removeListener('engine-setup-state', listener);
  },
});
