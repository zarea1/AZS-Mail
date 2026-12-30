const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('azs', {
  pickAttachments: () => ipcRenderer.invoke('pick-attachments'),
  pickFolder: () => ipcRenderer.invoke('pick-folder'),
  pickCsv: () => ipcRenderer.invoke('pick-csv'),
  validateAttachments: payload => ipcRenderer.invoke('validate-attachments', payload),
  testConnection: cfg => ipcRenderer.invoke('test-connection', cfg),
  sendMail: payload => ipcRenderer.invoke('send-mail', payload),
  cancelSend: () => ipcRenderer.invoke('cancel-send'),
  msLogin: opts => ipcRenderer.invoke('ms-login', opts),
  msLogout: () => ipcRenderer.invoke('ms-logout'),
  msStatus: () => ipcRenderer.invoke('ms-status'),
  sendGraph: payload => ipcRenderer.invoke('send-graph', payload),
  onProgress: cb => ipcRenderer.on('send-progress', (_e, data) => cb(data))
});
