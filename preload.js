'use strict';
const { contextBridge, ipcRenderer } = require('electron');

const invoke = (name) => (payload) => ipcRenderer.invoke(`azs:${name}`, payload);
const subscribe = (channel) => (cb) => {
  const listener = (_event, data) => cb(data);
  ipcRenderer.on(channel, listener);
  return () => ipcRenderer.removeListener(channel, listener);
};

contextBridge.exposeInMainWorld('azs', {
  // Lock
  lockStatus: invoke('lockStatus'),
  setupLock: invoke('setupLock'),
  unlock: invoke('unlock'),
  unlockWithRecovery: invoke('unlockWithRecovery'),
  lockNow: invoke('lockNow'),
  changeLockCode: invoke('changeLockCode'),
  setAutoLock: invoke('setAutoLock'),
  touchActivity: invoke('touchActivity'),
  onLocked: subscribe('azs:locked'),
  // Files / import wizard
  pickAttachments: invoke('pickAttachments'),
  pickFolder: invoke('pickFolder'),
  pickCsv: invoke('pickCsv'),
  pickDataFile: invoke('pickDataFile'),
  parseDataFile: invoke('parseDataFile'),
  parsePastedData: invoke('parsePastedData'),
  previewRecipients: invoke('previewRecipients'),
  downloadTemplate: invoke('downloadTemplate'),
  pickZipAttachments: invoke('pickZipAttachments'),
  extractZipAttachments: invoke('extractZipAttachments'),
  matchAttachments: invoke('matchAttachments'),
  validateAttachments: invoke('validateAttachments'),
  // Draft
  saveDraft: invoke('saveDraft'),
  getDraft: invoke('getDraft'),
  clearDraft: invoke('clearDraft'),
  // Sending
  testConnection: invoke('testConnection'),
  sendMail: invoke('sendMail'),
  cancelSend: invoke('cancelSend'),
  resumeCampaign: invoke('resumeCampaign'),
  onProgress: subscribe('azs:progress'),
  // Microsoft
  msLogin: invoke('msLogin'),
  msSwitchAccount: invoke('msSwitchAccount'),
  msDeviceStart: invoke('msDeviceStart'),
  msDeviceCancel: invoke('msDeviceCancel'),
  msLogout: invoke('msLogout'),
  msStatus: invoke('msStatus'),
  sendGraph: invoke('sendGraph'),
  sendOutlookCom: invoke('sendOutlookCom'),
  msTestConnection: invoke('msTestConnection'),
  msDiagnoseError: invoke('msDiagnoseError'),
  enterpriseGuide: invoke('enterpriseGuide'),
  itConsentPackage: invoke('itConsentPackage'),
  adminConsentUrl: invoke('adminConsentUrl'),
  fallbackRoutes: invoke('fallbackRoutes'),
  exportItPackage: invoke('exportItPackage'),
  outlookDetect: invoke('outlookDetect'),
  outlookTest: invoke('outlookTest'),
  onMsDevice: subscribe('azs:msDevice'),
  // History / settings
  getHistory: invoke('getHistory'),
  clearHistory: invoke('clearHistory'),
  exportHistory: invoke('exportHistory'),
  getSettings: invoke('getSettings'),
  saveSettings: invoke('saveSettings'),
  openExternal: (url) => ipcRenderer.invoke('azs:openExternal', { url }),
});
