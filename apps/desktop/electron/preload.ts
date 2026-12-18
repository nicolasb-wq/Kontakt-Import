import { contextBridge, ipcRenderer } from 'electron';

contextBridge.exposeInMainWorld('kontaktDesktop', {
  isElectron: true,
  platform: process.platform,
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
    loginHint?: string;
  }) => ipcRenderer.invoke('auth:microsoft-login', params),
  verifyEmailLogin: (params: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  }) => ipcRenderer.invoke('auth:email-verify', params),
  sendDirectSmtpVCard: (params: {
    creds: { email: string; password: string; smtpHost?: string; smtpPort?: number };
    to: string;
    contactCount: number;
    vcardContent: string;
    language?: 'de' | 'en';
  }) => ipcRenderer.invoke('mail:send-direct-smtp', params),
  extractDocument: (params: { fileName: string; bytes: Uint8Array | number[] }) =>
    ipcRenderer.invoke('file:extract-document', params),
  inspectAccdb: (params: { fileName: string; bytes: Uint8Array | number[]; password?: string }) =>
    ipcRenderer.invoke('file:inspect-accdb', params),
  localOutlookConnect: () => ipcRenderer.invoke('outlook:local-connect'),
  localOutlookListFolders: () => ipcRenderer.invoke('outlook:local-list-folders'),
  localOutlookCreateFolder: (displayName: string) =>
    ipcRenderer.invoke('outlook:local-create-folder', { displayName }),
  localOutlookListContacts: () => ipcRenderer.invoke('outlook:local-list-contacts'),
  localOutlookSync: (params: {
    folderId: string;
    items: Array<{
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
    }>;
  }) => ipcRenderer.invoke('outlook:local-sync', params),
  localOutlookUndo: (params: {
    deleteIds: string[];
    restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
  }) => ipcRenderer.invoke('outlook:local-undo', params),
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
  getAppVersion: () => ipcRenderer.invoke('app:get-version'),
  checkForUpdates: () => ipcRenderer.invoke('update:check'),
  installUpdateNow: () => ipcRenderer.invoke('update:install'),
  onUpdateStatus: (
    callback: (payload: {
      status: string;
      currentVersion?: string;
      version?: string;
      message?: string;
    }) => void,
  ) => {
    const listener = (
      _event: Electron.IpcRendererEvent,
      payload: {
        status: string;
        currentVersion?: string;
        version?: string;
        message?: string;
      },
    ) => callback(payload);
    ipcRenderer.on('update:status', listener);
    return () => ipcRenderer.removeListener('update:status', listener);
  },
});
