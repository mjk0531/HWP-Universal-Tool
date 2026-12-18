'use strict';
const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('api', {
  appInfo: () => ipcRenderer.invoke('app:info'),
  envCheck: (force) => ipcRenderer.invoke('env:check', force),
  getSettings: () => ipcRenderer.invoke('settings:get'),
  setSettings: (patch) => ipcRenderer.invoke('settings:set', patch),
  pickFiles: () => ipcRenderer.invoke('files:pick'),
  pickFolders: (recursive) => ipcRenderer.invoke('folders:pick', recursive),
  expandPaths: (paths, recursive) => ipcRenderer.invoke('paths:expand', paths, recursive),
  pickOutDir: (current) => ipcRenderer.invoke('outdir:pick', current),
  pickImage: (current) => ipcRenderer.invoke('image:pick', current),
  start: (items, opts) => ipcRenderer.invoke('convert:start', items, opts),
  stop: () => ipcRenderer.invoke('convert:stop'),
  openPath: (p) => ipcRenderer.invoke('shell:open', p),
  showItem: (p) => ipcRenderer.invoke('shell:show', p),
  pathForFile: (file) => { try { return webUtils.getPathForFile(file); } catch (e) { return ''; } },
  onEvent: (cb) => { ipcRenderer.on('convert:event', (_e, ev) => cb(ev)); },
});
