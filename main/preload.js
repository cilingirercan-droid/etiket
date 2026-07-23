const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
  pickExcel: () => ipcRenderer.invoke('pick-excel'),
  pickDocx: () => ipcRenderer.invoke('pick-docx'),
  readExcelInfo: (filePath) => ipcRenderer.invoke('read-excel-info', filePath),
  generate: (payload) => ipcRenderer.invoke('generate', payload),
  openFileLocation: (filePath) => ipcRenderer.invoke('open-file-location', filePath),
  onProgress: (callback) => ipcRenderer.on('progress', (event, msg) => callback(msg)),
});
