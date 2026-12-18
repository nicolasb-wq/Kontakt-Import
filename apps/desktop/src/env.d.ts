export interface DesktopBridge {
  isElectron: boolean;
  platform: string;
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
  }) => Promise<{ accessToken: string; expiresIn: number }>;
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
}

declare global {
  interface Window {
    kontaktDesktop?: DesktopBridge;
  }
}
