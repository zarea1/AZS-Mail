const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('azs', {
  pickAttachments: () => ipcRenderer.invoke('pick-attachments'),
  pickFolder: () => ipcRenderer.invoke('pick-folder'),
  pickCsv: () => ipcRenderer.invoke('pick-csv'),
  validateAttachments: payload => ipcRenderer.invoke('validate-attachments', payload),
  testConnection: cfg => ipcRenderer.invoke('test-connection', cfg),
  sendMail: payload => ipcRenderer.invoke('send-mail', payload),
  cancelSend: () => ipcRenderer.invoke('cancel-send'),
  onProgress: cb => ipcRenderer.on('send-progress', (_e, data) => cb(data))
});
