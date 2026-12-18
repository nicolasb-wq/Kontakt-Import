import type { ImportHistoryEntry } from '@kontakt-import/shared';

export interface DesktopBridge {
  isElectron: boolean;
  platform: string;
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
    includeMailRead?: boolean;
  }) => Promise<{ accessToken: string; expiresIn: number }>;
  extractDocument: (params: {
    fileName: string;
    bytes: number[];
  }) => Promise<{ text: string }>;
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
  checkForUpdates: () => Promise<{ status: string; message?: string }>;
  installUpdateNow: () => Promise<void>;
  onUpdateStatus: (
    callback: (payload: { status: string; version?: string; message?: string }) => void,
  ) => () => void;
}

declare global {
  interface Window {
    kontaktDesktop?: DesktopBridge;
  }
}
