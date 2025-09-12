const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  loadProducts: () => ipcRenderer.invoke('load-products')
});