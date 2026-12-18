import { contextBridge } from 'electron';

contextBridge.exposeInMainWorld('gstDesktop', {
  isElectron: true,
  platform: process.platform,
});
