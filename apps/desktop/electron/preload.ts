import { contextBridge, ipcRenderer } from 'electron';

contextBridge.exposeInMainWorld('kontaktDesktop', {
  isElectron: true,
  platform: process.platform,
  loginMicrosoft: (params: { clientId: string; tenantId?: string }) =>
    ipcRenderer.invoke('auth:microsoft-login', params),
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => ipcRenderer.invoke('file:save-text', params),
});
