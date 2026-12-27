'use strict';
const { contextBridge, ipcRenderer } = require('electron');

const call = (ch) => (...args) => ipcRenderer.invoke(ch, ...args);

contextBridge.exposeInMainWorld('jb', {
  init: call('init'),
  saveSettings: call('settings:save'),
  connect: call('auth:connect'),
  signOut: call('auth:signout'),
  refresh: call('inv:refresh'),
  loadLibraries: call('libs:load'),
  setLimits: call('libs:setLimits'),
  emptyBin: call('bin:empty'),
  scan: call('scan:start'),
  replan: call('scan:replan'),
  deleteVersions: call('scan:delete'),
  stop: call('stop'),
  testAlert: call('alerts:test'),
  saveExport: call('export:save'),
  openUrl: call('open:url'),
  setLanguage: call('lang:set'),
  updatePrompt: call('update:prompt'),
  updateCheck: call('update:check'),
  certStatus: call('cert:status'),
  certGenerate: call('cert:generate'),
  certExport: call('cert:export'),
  certImport: call('cert:import'),
  onEvent: (cb) => ipcRenderer.on('evt', (_e, data) => cb(data)),
});
