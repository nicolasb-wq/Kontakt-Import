import {
  contactsToOutlookCsv,
  contactsToVCard,
  toGraphContactPayload,
  type Contact,
  type OutlookExistingContact,
  type OutlookFolder,
  type SyncProgress,
  type SyncReport,
} from '@kontakt-import/shared';
import { BACKEND_URL } from './fileProcessor';

export interface MicrosoftSession {
  mode: 'live' | 'demo';
  accessToken?: string;
  userName: string;
  userEmail: string;
}

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

async function graphFetch<T>(accessToken: string, path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${GRAPH_BASE}${path}`, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
      ...(init?.headers ?? {}),
    },
  });

  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Microsoft Graph Fehler (${res.status}): ${body.slice(0, 200)}`);
  }

  if (res.status === 204) return {} as T;
  return (await res.json()) as T;
}

export async function loginWithMicrosoft(): Promise<MicrosoftSession> {
  const clientId = import.meta.env.VITE_MICROSOFT_CLIENT_ID?.trim();
  const tenantId = import.meta.env.VITE_MICROSOFT_TENANT_ID?.trim() || 'common';

  if (!clientId) {
    throw new Error(
      'VITE_MICROSOFT_CLIENT_ID ist noch nicht gesetzt. Bitte trage deine Azure App Registration Client ID in der .env ein – oder nutze den Demo-Modus zum sofortigen Testen.',
    );
  }

  if (!window.kontaktDesktop?.loginMicrosoft) {
    throw new Error(
      'Der native Microsoft-OAuth-Login läuft in der Desktop-App (Electron). Im Browser-Preview nutze bitte den Demo-Modus.',
    );
  }

  const { accessToken } = await window.kontaktDesktop.loginMicrosoft({ clientId, tenantId });
  const me = await graphFetch<{ displayName?: string; mail?: string; userPrincipalName?: string }>(
    accessToken,
    '/me?$select=displayName,mail,userPrincipalName',
  );

  return {
    mode: 'live',
    accessToken,
    userName: me.displayName || 'Microsoft Nutzer',
    userEmail: me.mail || me.userPrincipalName || '',
  };
}

export function createDemoSession(): MicrosoftSession {
  return {
    mode: 'demo',
    userName: 'Max Demo (Outlook 365)',
    userEmail: 'max.demo@outlook.de',
  };
}

export async function fetchOutlookFolders(session: MicrosoftSession): Promise<OutlookFolder[]> {
  if (session.mode === 'demo' || !session.accessToken) {
    return [
      { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
      { id: 'demo-clients', displayName: 'Kunden & Partner' },
      { id: 'demo-events', displayName: 'Messekontakte' },
    ];
  }

  const data = await graphFetch<{ value?: Array<{ id: string; displayName: string }> }>(
    session.accessToken,
    '/me/contactFolders?$top=50',
  );

  return [
    { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
    ...(data.value ?? []).map((f) => ({ id: f.id, displayName: f.displayName })),
  ];
}

export async function fetchExistingOutlookContacts(
  session: MicrosoftSession,
): Promise<OutlookExistingContact[]> {
  if (session.mode === 'demo' || !session.accessToken) {
    // Simulierter Bestand in Outlook (damit Anna Weber als Outlook-Duplikat erkannt wird)
    return [
      {
        id: 'outlook-demo-anna',
        displayName: 'Dr. Anna Weber',
        givenName: 'Anna',
        surname: 'Weber',
        companyName: 'Nordwind Solutions GmbH',
        emailAddresses: [{ address: 'anna.weber@nordwind.de' }],
        mobilePhone: '+49 170 4455661',
      },
    ];
  }

  const all: OutlookExistingContact[] = [];
  let nextPath: string | null =
    '/me/contacts?$top=200&$select=id,displayName,givenName,surname,companyName,emailAddresses,mobilePhone,businessPhones,homePhones';

  // Bis zu 1000 bestehende Kontakte für den Duplikat-Abgleich laden
  for (let page = 0; page < 5 && nextPath; page++) {
    const res = await fetch(nextPath.startsWith('http') ? nextPath : `${GRAPH_BASE}${nextPath}`, {
      headers: { Authorization: `Bearer ${session.accessToken}` },
    });
    if (!res.ok) break;
    const data = (await res.json()) as {
      value?: OutlookExistingContact[];
      '@odata.nextLink'?: string;
    };
    if (data.value) all.push(...data.value);
    nextPath = data['@odata.nextLink'] ?? null;
  }

  return all;
}

export async function syncContactsToOutlook(params: {
  session: MicrosoftSession;
  contacts: Contact[];
  folderId: string;
  extraCategories: string[];
  onProgress?: (progress: SyncProgress) => void;
}): Promise<SyncReport> {
  const { session, contacts, folderId, extraCategories, onProgress } = params;
  const selected = contacts.filter((c) => c.selected);

  const report: SyncReport = {
    created: 0,
    updated: 0,
    skipped: 0,
    errors: [],
  };

  for (let i = 0; i < selected.length; i++) {
    const contact = selected[i];
    onProgress?.({
      current: i + 1,
      total: selected.length,
      currentName: contact.displayName,
    });

    if (contact.duplicate && contact.duplicateAction === 'skip') {
      report.skipped++;
      continue;
    }

    if (session.mode === 'demo' || !session.accessToken) {
      await new Promise((r) => setTimeout(r, 180));
      if (contact.duplicate?.source === 'outlook' && contact.duplicateAction === 'update') {
        report.updated++;
      } else {
        report.created++;
      }
      continue;
    }

    try {
      const payload = toGraphContactPayload(contact, extraCategories);

      if (contact.duplicate?.source === 'outlook' && contact.duplicateAction === 'update') {
        await graphFetch(session.accessToken, `/me/contacts/${contact.duplicate.matchedId}`, {
          method: 'PATCH',
          body: JSON.stringify(payload),
        });
        report.updated++;
      } else {
        const endpoint =
          folderId && folderId !== 'default'
            ? `/me/contactFolders/${folderId}/contacts`
            : '/me/contacts';
        await graphFetch(session.accessToken, endpoint, {
          method: 'POST',
          body: JSON.stringify(payload),
        });
        report.created++;
      }
    } catch (err) {
      report.errors.push({
        contactId: contact.id,
        displayName: contact.displayName,
        message: err instanceof Error ? err.message : String(err),
      });
    }
  }

  return report;
}

export async function sendFallbackEmail(params: {
  to: string;
  contacts: Contact[];
  language: 'de' | 'en';
}): Promise<{ sent: boolean; message: string }> {
  const res = await fetch(`${BACKEND_URL}/api/send-email`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(params),
  });
  const data = (await res.json().catch(() => ({}))) as {
    sent?: boolean;
    message?: string;
    error?: string;
  };
  if (!res.ok) {
    throw new Error(data.error || `HTTP ${res.status}`);
  }
  return {
    sent: Boolean(data.sent),
    message: data.message || 'Anfrage verarbeitet.',
  };
}

export async function saveLocalExport(
  contacts: Contact[],
  format: 'vcf' | 'csv',
): Promise<boolean> {
  const selected = contacts.filter((c) => c.selected);
  const content = format === 'vcf' ? contactsToVCard(selected) : contactsToOutlookCsv(selected);
  const defaultName = format === 'vcf' ? 'kontakte.vcf' : 'outlook-kontakte.csv';

  if (window.kontaktDesktop?.saveTextFile) {
    const res = await window.kontaktDesktop.saveTextFile({
      defaultName,
      content,
      filterName: format === 'vcf' ? 'vCard Datei' : 'Outlook CSV Datei',
      extension: format,
    });
    return res.saved;
  }

  // Browser-Fallback (Blob-Download)
  const blob = new Blob([content], {
    type: format === 'vcf' ? 'text/vcard;charset=utf-8' : 'text/csv;charset=utf-8',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = defaultName;
  a.click();
  URL.revokeObjectURL(url);
  return true;
}
