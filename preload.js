const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('azs', {
  pickAttachments: () => ipcRenderer.invoke('pick-attachments'),
  pickCsv: () => ipcRenderer.invoke('pick-csv'),
  testConnection: cfg => ipcRenderer.invoke('test-connection', cfg),
  sendMail: payload => ipcRenderer.invoke('send-mail', payload),
  onProgress: cb => ipcRenderer.on('send-progress', (_e, data) => cb(data))
});
