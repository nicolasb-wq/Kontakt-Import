import type {
  ImportHistoryEntry,
  OutlookExistingContact,
  OutlookFolder,
} from '@kontakt-import/shared';

export interface DesktopBridge {
  isElectron: boolean;
  platform: string;
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
    loginHint?: string;
  }) => Promise<{ accessToken: string; expiresIn: number }>;
  verifyEmailLogin: (params: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  }) => Promise<{ verified: boolean; host: string; port: number }>;
  sendDirectSmtpVCard: (params: {
    creds: { email: string; password: string; smtpHost?: string; smtpPort?: number };
    to: string;
    contactCount: number;
    vcardContent: string;
    language?: 'de' | 'en';
  }) => Promise<{ sent: boolean; message: string }>;
  extractDocument: (params: {
    fileName: string;
    bytes: Uint8Array | number[];
  }) => Promise<{ text: string; format?: string }>;
  inspectAccdb: (params: {
    fileName: string;
    bytes: Uint8Array | number[];
    password?: string;
  }) => Promise<{ sheets: Array<{ name: string; rows: string[][] }> }>;
  localOutlookConnect: () => Promise<{ userName: string; userEmail: string }>;
  localOutlookListFolders: () => Promise<OutlookFolder[]>;
  localOutlookCreateFolder: (displayName: string) => Promise<OutlookFolder>;
  localOutlookListContacts: () => Promise<OutlookExistingContact[]>;
  localOutlookSync: (params: {
    folderId: string;
    items: Array<{
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
    }>;
  }) => Promise<Array<{ index: number; ok: boolean; entryId?: string; error?: string }>>;
  localOutlookUndo: (params: {
    deleteIds: string[];
    restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
  }) => Promise<{ deleted: number; restored: number; errors: string[] }>;
  pickFolderFiles: () => Promise<
    Array<{ name: string; bytes: number[]; mimeType: string }>
  >;
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  saveBinaryFile: (params: {
    defaultName: string;
    bytes: number[];
    filterName: string;
    extension: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  printHtmlToPdf: (params: {
    defaultName: string;
    html: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  loadHistory: () => Promise<ImportHistoryEntry[]>;
  saveHistory: (entries: ImportHistoryEntry[]) => Promise<{ saved: boolean }>;
  getAppVersion: () => Promise<string>;
  checkForUpdates: () => Promise<{
    status: string;
    currentVersion?: string;
    version?: string;
    message?: string;
  }>;
  installUpdateNow: () => Promise<{ started: boolean; message?: string }>;
  onUpdateStatus: (
    callback: (payload: {
      status: string;
      currentVersion?: string;
      version?: string;
      message?: string;
    }) => void,
  ) => () => void;
}

declare global {
  interface Window {
    kontaktDesktop?: DesktopBridge;
  }
}
