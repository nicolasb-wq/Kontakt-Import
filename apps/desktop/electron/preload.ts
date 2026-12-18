import { contextBridge, ipcRenderer } from 'electron';

contextBridge.exposeInMainWorld('kontaktDesktop', {
  isElectron: true,
  platform: process.platform,
  loginMicrosoft: (params: { clientId: string; tenantId?: string; includeMailRead?: boolean }) =>
    ipcRenderer.invoke('auth:microsoft-login', params),
  extractDocument: (params: { fileName: string; bytes: number[] }) =>
    ipcRenderer.invoke('file:extract-document', params),
  pickFolderFiles: () => ipcRenderer.invoke('file:pick-folder'),
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => ipcRenderer.invoke('file:save-text', params),
  saveBinaryFile: (params: {
    defaultName: string;
    bytes: number[];
    filterName: string;
    extension: string;
  }) => ipcRenderer.invoke('file:save-binary', params),
  printHtmlToPdf: (params: { defaultName: string; html: string }) =>
    ipcRenderer.invoke('file:print-html-to-pdf', params),
  loadHistory: () => ipcRenderer.invoke('history:load'),
  saveHistory: (entries: unknown[]) => ipcRenderer.invoke('history:save', entries),
  checkForUpdates: () => ipcRenderer.invoke('update:check'),
  installUpdateNow: () => ipcRenderer.invoke('update:install'),
  onUpdateStatus: (
    callback: (payload: { status: string; version?: string; message?: string }) => void,
  ) => {
    const listener = (
      _event: Electron.IpcRendererEvent,
      payload: { status: string; version?: string; message?: string },
    ) => callback(payload);
    ipcRenderer.on('update:status', listener);
    return () => ipcRenderer.removeListener('update:status', listener);
  },
});
