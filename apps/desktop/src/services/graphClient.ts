import {
  contactsToExcelBuffer,
  contactsToGoogleCsv,
  contactsToIndividualVCardZip,
  contactsToLdif,
  contactsToOutlookCsv,
  contactsToPrintableHtml,
  contactsToVCard,
  generateId,
  mergeContactWithOutlook,
  normalizeContact,
  parseUnstructuredTextHeuristic,
  stripHtmlToText,
  toGraphContactPayload,
  type Contact,
  type ExtractResponse,
  type ImportHistoryEntry,
  type OutlookExistingContact,
  type OutlookFolder,
  type SyncProgress,
  type SyncReport,
  type SyncUndoRecord,
  type VCardVersion,
} from '@kontakt-import/shared';
import { BACKEND_URL } from './fileProcessor';

export interface MicrosoftSession {
  mode: 'live' | 'local-outlook' | 'demo';
  accessToken?: string;
  userName: string;
  userEmail: string;
}

export interface SavedMicrosoftConfig {
  clientId: string;
  tenantId: string;
}

const MS_CONFIG_KEY = 'kontakt_import_microsoft_config_v1';
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

export function getSavedMicrosoftConfig(): SavedMicrosoftConfig {
  const envClient = import.meta.env.VITE_MICROSOFT_CLIENT_ID?.trim() || '';
  const envTenant = import.meta.env.VITE_MICROSOFT_TENANT_ID?.trim() || 'common';
  try {
    const raw = localStorage.getItem(MS_CONFIG_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<SavedMicrosoftConfig>;
      return {
        clientId: (parsed.clientId ?? '').trim() || envClient,
        tenantId: (parsed.tenantId ?? '').trim() || envTenant || 'common',
      };
    }
  } catch {
    // localStorage optional
  }
  return { clientId: envClient, tenantId: envTenant };
}

export function saveMicrosoftConfig(config: SavedMicrosoftConfig): void {
  try {
    localStorage.setItem(
      MS_CONFIG_KEY,
      JSON.stringify({
        clientId: config.clientId.trim(),
        tenantId: config.tenantId.trim() || 'common',
      }),
    );
  } catch {
    // localStorage optional
  }
}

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

export async function loginWithMicrosoft(
  overrideClientId?: string,
  overrideTenantId?: string,
): Promise<MicrosoftSession> {
  const saved = getSavedMicrosoftConfig();
  const clientId = overrideClientId?.trim() || saved.clientId;
  const tenantId = overrideTenantId?.trim() || saved.tenantId || 'common';

  if (!clientId) {
    throw new Error(
      'Keine Microsoft Client-ID hinterlegt. Bitte trage deine Azure App Client-ID im Anmelde-Dialog ein oder verbinde direkt dein lokales Windows Outlook.',
    );
  }

  if (!window.kontaktDesktop?.loginMicrosoft) {
    throw new Error(
      'Der native Microsoft-OAuth-Login läuft in der Desktop-App (Electron). Im Browser-Preview nutze bitte den Demo-Modus.',
    );
  }

  saveMicrosoftConfig({ clientId, tenantId });

  const { accessToken } = await window.kontaktDesktop.loginMicrosoft({
    clientId,
    tenantId,
    includeMailRead: true,
  });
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

export async function connectLocalWindowsOutlook(): Promise<MicrosoftSession> {
  if (!window.kontaktDesktop?.localOutlookConnect) {
    throw new Error(
      'Die lokale Outlook-Direktverbindung funktioniert nur in der Windows Desktop-App.',
    );
  }
  const info = await window.kontaktDesktop.localOutlookConnect();
  return {
    mode: 'local-outlook',
    userName: info.userName || 'Lokales Outlook',
    userEmail: info.userEmail || 'Windows Outlook Desktop',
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
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookListFolders) {
      throw new Error('Lokale Outlook-Brücke nicht verfügbar.');
    }
    return await window.kontaktDesktop.localOutlookListFolders();
  }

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

export async function createOutlookFolder(
  session: MicrosoftSession,
  displayName: string,
): Promise<OutlookFolder> {
  const cleanName = displayName.trim();
  if (!cleanName) throw new Error('Ordnername darf nicht leer sein.');

  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookCreateFolder) {
      throw new Error('Lokale Outlook-Brücke nicht verfügbar.');
    }
    return await window.kontaktDesktop.localOutlookCreateFolder(cleanName);
  }

  if (session.mode === 'demo' || !session.accessToken) {
    return {
      id: `demo-folder-${Date.now()}`,
      displayName: cleanName,
    };
  }

  const created = await graphFetch<{ id: string; displayName: string }>(
    session.accessToken,
    '/me/contactFolders',
    {
      method: 'POST',
      body: JSON.stringify({ displayName: cleanName }),
    },
  );
  return { id: created.id, displayName: created.displayName };
}

export async function fetchExistingOutlookContacts(
  session: MicrosoftSession,
): Promise<OutlookExistingContact[]> {
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookListContacts) {
      return [];
    }
    return await window.kontaktDesktop.localOutlookListContacts();
  }

  if (session.mode === 'demo' || !session.accessToken) {
    return [
      {
        id: 'outlook-demo-anna',
        title: 'Dr.',
        displayName: 'Dr. Anna Weber',
        givenName: 'Anna',
        surname: 'Weber',
        companyName: 'Nordwind Solutions GmbH',
        department: 'Geschäftsführung',
        emailAddresses: [{ address: 'anna.weber@nordwind.de' }],
        mobilePhone: '+49 170 4455661',
        businessAddress: {
          street: 'Elbchaussee 42',
          postalCode: '22765',
          city: 'Hamburg',
          countryOrRegion: 'Deutschland',
        },
        personalNotes: 'Bestandskontakt im Demo-Outlook-Konto',
        categories: ['Bestand'],
      },
    ];
  }

  const all: OutlookExistingContact[] = [];
  let nextPath: string | null =
    '/me/contacts?$top=200&$select=id,title,displayName,givenName,middleName,surname,companyName,department,jobTitle,emailAddresses,mobilePhone,businessPhones,homePhones,businessAddress,homeAddress,otherAddress,businessHomePage,birthday,personalNotes,categories';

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

function isAbortError(err: unknown): boolean {
  return (
    (err instanceof DOMException && err.name === 'AbortError') ||
    (err instanceof Error && err.name === 'AbortError')
  );
}

function abortableDelay(ms: number, signal?: AbortSignal): Promise<void> {
  if (signal?.aborted) {
    return Promise.reject(new DOMException('Aborted', 'AbortError'));
  }
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(new DOMException('Aborted', 'AbortError'));
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

export async function scanOutlookMailboxSignatures(
  session: MicrosoftSession,
  limit = 20,
  defaultCountryCode?: string,
  signal?: AbortSignal,
): Promise<Contact[]> {
  if (session.mode === 'local-outlook') {
    throw new Error(
      'Der Postfach-Signatur-Scan benötigt die Anmeldung über das Microsoft-Konto (Graph API).',
    );
  }
  if (session.mode === 'demo' || !session.accessToken) {
    await abortableDelay(450, signal);
    return [
      normalizeContact(
        {
          firstName: 'Stefan',
          lastName: 'Krämer',
          company: 'Krämer Logistik GmbH',
          jobTitle: 'Leiter Fuhrpark',
          emails: [{ address: 's.kraemer@kraemer-logistik.de' }],
          phones: [
            { number: '+49 221 908877', type: 'business' },
            { number: '+49 173 6611220', type: 'mobile' },
          ],
          addresses: [
            {
              type: 'business',
              street: 'Industriering 14',
              postalCode: '50679',
              city: 'Köln',
              country: 'Deutschland',
            },
          ],
          notes: 'Aus Outlook-Posteingang erkannt (Signatur)',
        },
        'Outlook-Postfach (Demo)',
        defaultCountryCode,
      ),
      normalizeContact(
        {
          title: 'Dr.',
          firstName: 'Katrin',
          lastName: 'Vogel',
          company: 'Vogel & Partner Rechtsanwälte',
          jobTitle: 'Partnerin',
          emails: [{ address: 'vogel@vogel-partner.de' }],
          phones: [{ number: '+49 69 7744110', type: 'business' }],
          addresses: [
            {
              type: 'business',
              street: 'Taunusanlage 12',
              postalCode: '60325',
              city: 'Frankfurt am Main',
              country: 'Deutschland',
            },
          ],
          notes: 'Aus Outlook-Posteingang erkannt (Signatur)',
        },
        'Outlook-Postfach (Demo)',
        defaultCountryCode,
      ),
    ];
  }

  const data = await graphFetch<{
    value?: Array<{
      subject?: string;
      from?: { emailAddress?: { name?: string; address?: string } };
      body?: { contentType?: string; content?: string };
    }>;
  }>(
    session.accessToken,
    `/me/messages?$top=${limit}&$select=subject,from,body&$orderby=receivedDateTime desc`,
    { signal },
  );

  const combinedBlocks: string[] = [];
  for (const msg of data.value ?? []) {
    if (signal?.aborted) {
      throw new DOMException('Aborted', 'AbortError');
    }
    const rawBody = msg.body?.content ?? '';
    const plain =
      msg.body?.contentType === 'html' ? stripHtmlToText(rawBody) : rawBody;
    // Signatur steht typischerweise am Ende der Mail -> letzte 1200 Zeichen
    const tail = plain.slice(-1200).trim();
    if (tail) {
      combinedBlocks.push(tail);
    }
  }

  if (combinedBlocks.length === 0) return [];
  const joinedText = combinedBlocks.join('\n\n---\n\n');

  try {
    const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ text: joinedText, sourceFile: 'Outlook-Postfach' }),
      signal,
    });
    if (res.ok) {
      const parsed = (await res.json()) as ExtractResponse;
      return (parsed.contacts ?? []).map((c) =>
        normalizeContact(c, 'Outlook-Postfach', defaultCountryCode),
      );
    }
  } catch (err) {
    if (isAbortError(err)) throw err;
    // Offline-Fallback
  }

  return parseUnstructuredTextHeuristic(joinedText, 'Outlook-Postfach', defaultCountryCode);
}

export async function syncContactsToOutlook(params: {
  session: MicrosoftSession;
  contacts: Contact[];
  outlookContacts: OutlookExistingContact[];
  folderId: string;
  folderName: string;
  extraCategories: string[];
  signal?: AbortSignal;
  onProgress?: (progress: SyncProgress) => void;
}): Promise<{ report: SyncReport; historyEntry: ImportHistoryEntry }> {
  const {
    session,
    contacts,
    outlookContacts,
    folderId,
    folderName,
    extraCategories,
    signal,
    onProgress,
  } = params;
  const selected = contacts.filter((c) => c.selected);
  const outlookById = new Map(outlookContacts.map((oc) => [oc.id, oc]));

  const report: SyncReport = {
    created: 0,
    updated: 0,
    skipped: 0,
    errors: [],
    aborted: false,
  };
  const createdOutlookIds: string[] = [];
  const updatedSnapshots: SyncUndoRecord[] = [];

  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookSync) {
      throw new Error('Lokale Outlook-Synchronisierung nicht verfügbar.');
    }

    const queue: Array<{
      contact: Contact;
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
      previousPayload?: Record<string, unknown>;
    }> = [];

    for (let i = 0; i < selected.length; i++) {
      const contact = selected[i];
      if (contact.duplicate && contact.duplicateAction === 'skip') {
        report.skipped++;
        continue;
      }
      const existingOutlook =
        contact.duplicate?.source === 'outlook'
          ? outlookById.get(contact.duplicate.matchedId)
          : undefined;

      if (existingOutlook && contact.duplicateAction === 'update') {
        const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
        queue.push({
          contact,
          action: 'update',
          targetEntryId: existingOutlook.id,
          payload: merged.mergedPayload,
          previousPayload: merged.previousPayload,
        });
      } else {
        queue.push({
          contact,
          action: 'create',
          payload: toGraphContactPayload(contact, extraCategories),
        });
      }
    }

    const CHUNK = 10;
    for (let offset = 0; offset < queue.length; offset += CHUNK) {
      if (signal?.aborted) {
        report.aborted = true;
        break;
      }

      const slice = queue.slice(offset, offset + CHUNK);
      const lastInSlice = slice[slice.length - 1];
      onProgress?.({
        current: Math.min(selected.length, offset + slice.length + report.skipped),
        total: selected.length,
        currentName: lastInSlice.contact.displayName,
      });

      const results = await window.kontaktDesktop.localOutlookSync({
        folderId,
        items: slice.map((q) => ({
          action: q.action,
          targetEntryId: q.targetEntryId,
          payload: q.payload,
        })),
      });

      for (const r of results) {
        const q = slice[r.index];
        if (!q) continue;
        if (r.ok) {
          if (q.action === 'update' && q.targetEntryId && q.previousPayload) {
            updatedSnapshots.push({
              outlookId: q.targetEntryId,
              displayName: q.contact.displayName,
              previousPayload: q.previousPayload,
            });
            report.updated++;
          } else {
            if (r.entryId) createdOutlookIds.push(r.entryId);
            report.created++;
          }
        } else {
          report.errors.push({
            contactId: q.contact.id,
            displayName: q.contact.displayName,
            message: r.error || 'Fehler beim Speichern in lokalem Outlook.',
          });
        }
      }
    }
  } else {
    for (let i = 0; i < selected.length; i++) {
      if (signal?.aborted) {
        report.aborted = true;
        break;
      }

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

      const existingOutlook =
        contact.duplicate?.source === 'outlook'
          ? outlookById.get(contact.duplicate.matchedId)
          : undefined;

      if (session.mode === 'demo' || !session.accessToken) {
        try {
          await abortableDelay(140, signal);
        } catch (err) {
          if (isAbortError(err)) {
            report.aborted = true;
            break;
          }
          throw err;
        }
        if (existingOutlook && contact.duplicateAction === 'update') {
          const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
          updatedSnapshots.push({
            outlookId: existingOutlook.id,
            displayName: contact.displayName,
            previousPayload: merged.previousPayload,
          });
          report.updated++;
        } else {
          createdOutlookIds.push(`demo-created-${contact.id}`);
          report.created++;
        }
        continue;
      }

      try {
        if (existingOutlook && contact.duplicateAction === 'update') {
          const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
          await graphFetch(session.accessToken, `/me/contacts/${existingOutlook.id}`, {
            method: 'PATCH',
            body: JSON.stringify(merged.mergedPayload),
            signal,
          });
          updatedSnapshots.push({
            outlookId: existingOutlook.id,
            displayName: contact.displayName,
            previousPayload: merged.previousPayload,
          });
          report.updated++;
        } else {
          const payload = toGraphContactPayload(contact, extraCategories);
          const endpoint =
            folderId && folderId !== 'default'
              ? `/me/contactFolders/${folderId}/contacts`
              : '/me/contacts';
          const created = await graphFetch<{ id?: string }>(session.accessToken, endpoint, {
            method: 'POST',
            body: JSON.stringify(payload),
            signal,
          });
          if (created.id) {
            createdOutlookIds.push(created.id);
          }
          report.created++;
        }
      } catch (err) {
        if (isAbortError(err)) {
          report.aborted = true;
          break;
        }
        report.errors.push({
          contactId: contact.id,
          displayName: contact.displayName,
          message: err instanceof Error ? err.message : String(err),
        });
      }
    }
  }

  const historyEntry: ImportHistoryEntry = {
    id: generateId(),
    timestamp: new Date().toISOString(),
    sourceFiles: Array.from(new Set(selected.map((c) => c.sourceFile))),
    folderName,
    mode: session.mode,
    report,
    createdOutlookIds,
    updatedSnapshots,
    backupVCard: contactsToVCard(selected, '3.0'),
    undone: false,
  };

  return { report, historyEntry };
}

export async function undoOutlookSync(
  session: MicrosoftSession,
  entry: ImportHistoryEntry,
): Promise<{ deleted: number; restored: number; errors: string[] }> {
  let deleted = 0;
  let restored = 0;
  const errors: string[] = [];

  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookUndo) {
      return { deleted: 0, restored: 0, errors: ['Lokales Outlook Undo nicht verfügbar.'] };
    }
    return await window.kontaktDesktop.localOutlookUndo({
      deleteIds: entry.createdOutlookIds,
      restoreItems: entry.updatedSnapshots.map((s) => ({
        entryId: s.outlookId,
        payload: s.previousPayload,
      })),
    });
  }

  if (session.mode === 'demo' || !session.accessToken) {
    await new Promise((r) => setTimeout(r, 350));
    return {
      deleted: entry.createdOutlookIds.length,
      restored: entry.updatedSnapshots.length,
      errors: [],
    };
  }

  for (const id of entry.createdOutlookIds) {
    try {
      await graphFetch(session.accessToken, `/me/contacts/${id}`, { method: 'DELETE' });
      deleted++;
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err));
    }
  }

  for (const snap of entry.updatedSnapshots) {
    try {
      await graphFetch(session.accessToken, `/me/contacts/${snap.outlookId}`, {
        method: 'PATCH',
        body: JSON.stringify(snap.previousPayload),
      });
      restored++;
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err));
    }
  }

  return { deleted, restored, errors };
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

function triggerBrowserDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(url);
}

export type ExportFormat =
  | 'vcf'
  | 'vcf-zip'
  | 'csv'
  | 'google-csv'
  | 'xlsx'
  | 'ldif'
  | 'pdf';

export async function saveLocalExport(
  contacts: Contact[],
  format: ExportFormat,
  options?: {
    vCardVersion?: VCardVersion;
    zipNaming?: 'fullname' | 'lastname_first' | 'company_name';
    defaultBaseName?: string;
  },
): Promise<boolean> {
  const version = options?.vCardVersion ?? '3.0';
  const base = options?.defaultBaseName || 'kontakte';

  if (format === 'vcf-zip') {
    const zipBytes = await contactsToIndividualVCardZip(
      contacts,
      version,
      options?.zipNaming ?? 'fullname',
    );
    const fileName = `${base}-einzel-vcards.zip`;
    if (window.kontaktDesktop?.saveBinaryFile) {
      const res = await window.kontaktDesktop.saveBinaryFile({
        defaultName: fileName,
        bytes: Array.from(zipBytes),
        filterName: 'ZIP Archiv',
        extension: 'zip',
      });
      return res.saved;
    }
    triggerBrowserDownload(new Blob([zipBytes.slice()], { type: 'application/zip' }), fileName);
    return true;
  }

  if (format === 'xlsx') {
    const xlsxBytes = contactsToExcelBuffer(contacts);
    const fileName = `${base}.xlsx`;
    if (window.kontaktDesktop?.saveBinaryFile) {
      const res = await window.kontaktDesktop.saveBinaryFile({
        defaultName: fileName,
        bytes: Array.from(xlsxBytes),
        filterName: 'Excel Arbeitsmappe',
        extension: 'xlsx',
      });
      return res.saved;
    }
    triggerBrowserDownload(
      new Blob([xlsxBytes.slice()], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      fileName,
    );
    return true;
  }

  if (format === 'pdf') {
    const html = contactsToPrintableHtml(contacts);
    const fileName = `${base}.pdf`;
    if (window.kontaktDesktop?.printHtmlToPdf) {
      const res = await window.kontaktDesktop.printHtmlToPdf({
        defaultName: fileName,
        html,
      });
      return res.saved;
    }
    const win = window.open('', '_blank');
    if (win) {
      win.document.write(html);
      win.document.close();
      win.focus();
      win.print();
    }
    return true;
  }

  let content = '';
  let defaultName = `${base}.vcf`;
  let filterName = 'vCard Datei';
  let extension = 'vcf';
  let mime = 'text/vcard;charset=utf-8';

  if (format === 'vcf') {
    content = contactsToVCard(contacts, version);
  } else if (format === 'csv') {
    content = contactsToOutlookCsv(contacts);
    defaultName = `outlook-${base}.csv`;
    filterName = 'Outlook CSV Datei';
    extension = 'csv';
    mime = 'text/csv;charset=utf-8';
  } else if (format === 'google-csv') {
    content = contactsToGoogleCsv(contacts);
    defaultName = `google-${base}.csv`;
    filterName = 'Google CSV Datei';
    extension = 'csv';
    mime = 'text/csv;charset=utf-8';
  } else if (format === 'ldif') {
    content = contactsToLdif(contacts);
    defaultName = `thunderbird-${base}.ldif`;
    filterName = 'Thunderbird LDIF';
    extension = 'ldif';
    mime = 'text/plain;charset=utf-8';
  }

  if (window.kontaktDesktop?.saveTextFile) {
    const res = await window.kontaktDesktop.saveTextFile({
      defaultName,
      content,
      filterName,
      extension,
    });
    return res.saved;
  }

  triggerBrowserDownload(new Blob([content], { type: mime }), defaultName);
  return true;
}
