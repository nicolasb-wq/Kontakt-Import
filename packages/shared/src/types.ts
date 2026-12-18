/**
 * @file types.ts
 * @description Zentrale TypeScript-Typdefinitionen und Domänen-Schnittstellen für `@kontakt-import/shared`.
 * Definiert das einheitliche interne Kontaktmodell (`Contact`), die Outlook-/Microsoft-Graph-Strukturen,
 * Synchronisationsberichte, Tabellen-Inspektionsdaten, Smart-Merge-Diffs und den Import-Verlauf.
 * Bildet den typsicheren Vertrag zwischen allen Modulen in `packages/shared`, der Desktop-App
 * (`apps/desktop/src/**`, `apps/desktop/electron/localOutlook.ts`) und dem Backend (`apps/backend/src/**`).
 */

/** Zulässige Kategorien für Telefonnummern im internen Kontaktmodell. */
export type PhoneType = 'mobile' | 'business' | 'home' | 'other';
/** Zulässige Kategorien für Postadressen im internen Kontaktmodell und bei Outlook. */
export type AddressType = 'business' | 'home' | 'other';
/** Vorgesehene Synchronisationsaktion bei erkannten Duplikaten (`skip` = überspringen, `update` = zusammenführen, `create` = neu anlegen). */
export type DuplicateAction = 'skip' | 'update' | 'create';
/** Herkunft eines erkannten Duplikat-Treffers (innerhalb der hochgeladenen Datei oder bereits in Outlook vorhanden). */
export type DuplicateSource = 'file' | 'outlook';
/** Unterstützte vCard-Spezifikationsversionen beim Export (`.vcf` und Einzel-vCard-ZIP). */
export type VCardVersion = '2.1' | '3.0' | '4.0';

/**
 * Alle Ziel-Feldnamen, auf die Tabellenspalten oder XML-Tags beim Spalten-Mapping abgebildet werden können.
 * `'ignore'` markiert Spalten ohne Kontaktrelevanz (z. B. IBAN, Vertragsnummern oder Beträge).
 */
export type MappableField =
  | 'ignore'
  | 'title'
  | 'firstName'
  | 'middleName'
  | 'lastName'
  | 'fullName'
  | 'nickName'
  | 'company'
  | 'department'
  | 'jobTitle'
  | 'profession'
  | 'officeLocation'
  | 'spouseName'
  | 'email'
  | 'email2'
  | 'email3'
  | 'mobile'
  | 'businessPhone'
  | 'homePhone'
  | 'street'
  | 'postalCode'
  | 'city'
  | 'state'
  | 'country'
  | 'homeStreet'
  | 'homePostalCode'
  | 'homeCity'
  | 'homeState'
  | 'homeCountry'
  | 'website'
  | 'birthday'
  | 'notes'
  | 'categories'
  | 'photoUrl';

/** Strukturierte E-Mail-Adresse eines Kontakts inklusive optionalem Anzeigenamen. */
export interface ContactEmail {
  address: string;
  name?: string;
}

/** Strukturierte Telefonnummer eines Kontakts inklusive Outlook-kompatibler Typisierung. */
export interface ContactPhone {
  number: string;
  type: PhoneType;
}

/** Strukturierte Postadresse eines Kontakts mit getrennten Adresskomponenten. */
export interface ContactAddress {
  type: AddressType;
  street?: string;
  postalCode?: string;
  city?: string;
  state?: string;
  country?: string;
}

/** Detailinformationen zu einem gefundenen Duplikat für die Anzeige und Merge-Vorschau in der Prüf-UI. */
export interface DuplicateMatch {
  source: DuplicateSource;
  matchedId: string;
  matchedName: string;
  reason: 'email' | 'phone' | 'name';
}

/**
 * Zentrales internes Kontaktmodell der Anwendung.
 * Dient als einheitliche Zielstruktur für alle Parser, den KI-Extraktor, die Review-UI,
 * die Dublettenprüfung sowie sämtliche Exporter und Outlook-Synchronisationspfade.
 */
export interface Contact {
  id: string;
  /** Quelle (z. B. Dateiname oder "Zwischenablage") */
  sourceFile: string;
  selected: boolean;

  // Name
  title?: string;
  firstName: string;
  middleName?: string;
  lastName: string;
  displayName: string;
  nickName?: string;

  // Organisation
  company?: string;
  department?: string;
  jobTitle?: string;
  profession?: string;
  officeLocation?: string;

  // Kommunikationsdaten (erweitert für Outlook)
  emails: ContactEmail[];
  phones: ContactPhone[];
  addresses: ContactAddress[];
  website?: string;

  // Profilfoto (URI oder Base64-Daten)
  photoUrl?: string;
  photoBase64?: string;

  // Zusätzliche Outlook-Felder
  spouseName?: string;
  birthday?: string; // YYYY-MM-DD
  notes?: string;
  categories: string[];

  // Qualität & Duplikate
  warnings: string[];
  duplicate?: DuplicateMatch;
  duplicateAction: DuplicateAction;
}

/** Zielordner für Kontakte in Outlook (Microsoft Graph oder lokales Outlook via COM). */
export interface OutlookFolder {
  id: string;
  displayName: string;
  isDefault?: boolean;
}

/** Adressstruktur im Format der Microsoft Graph API (`countryOrRegion` statt `country`). */
export interface GraphAddress {
  street?: string;
  city?: string;
  state?: string;
  postalCode?: string;
  countryOrRegion?: string;
}

/**
 * Repräsentation eines bereits in Outlook gespeicherten Kontakts.
 * Wird beim Abruf über Graph API oder `localOutlook.ts` verwendet, um Duplikate
 * zu erkennen, Smart-Merges zu berechnen und Backups zu exportieren.
 */
export interface OutlookExistingContact {
  id: string;
  displayName: string;
  title?: string;
  givenName?: string;
  middleName?: string;
  surname?: string;
  nickName?: string;
  companyName?: string;
  department?: string;
  jobTitle?: string;
  profession?: string;
  officeLocation?: string;
  spouseName?: string;
  emailAddresses?: Array<{ address?: string; name?: string }>;
  mobilePhone?: string;
  businessPhones?: string[];
  homePhones?: string[];
  businessAddress?: GraphAddress;
  homeAddress?: GraphAddress;
  otherAddress?: GraphAddress;
  businessHomePage?: string;
  birthday?: string;
  personalNotes?: string;
  categories?: string[];
}

/** Fortschrittsereignis während der laufenden Synchronisation nach Outlook. */
export interface SyncProgress {
  current: number;
  total: number;
  currentName: string;
}

/** Einzelner fehlgeschlagener Kontakt während eines Sync-Laufs inklusive Fehlermeldung. */
export interface SyncItemError {
  contactId: string;
  displayName: string;
  message: string;
}

/** Abschlussbericht eines Outlook-Sync- oder Rollback-Durchlaufs. */
export interface SyncReport {
  created: number;
  updated: number;
  skipped: number;
  errors: SyncItemError[];
  aborted?: boolean;
}

/** Eingabekategorie einer hochgeladenen Datei für die Hybrid-Pipeline (`fileProcessor.ts` / `app.ts`). */
export type SupportedInputKind = 'structured' | 'unstructured' | 'image';

/** Standardisierte Antwortstruktur des Backend-Extraktionsendpunkts (`/api/extract`). */
export interface ExtractResponse {
  contacts: Partial<Contact>[];
  mode: 'ai' | 'heuristic';
  warnings?: string[];
}

/** Gespeichertes benutzerdefiniertes Spalten-Mapping-Preset für wiederkehrende Tabellenformate. */
export interface MappingPreset {
  id: string;
  name: string;
  mapping: Record<string, MappableField>;
  createdAt: string;
}

/** Aufbereitete Vorschau eines einzelnen Tabellenblatts inklusive automatisch vorgeschlagenem Spalten-Mapping. */
export interface SheetPreview {
  sheetName: string;
  headers: string[];
  rows: string[][];
  rowCount: number;
  suggestedMapping: Record<number, MappableField>;
}

/** Gesamtergebnis der Tabellen-Inspektion einer CSV-, Excel- oder Access-Datei für `ColumnMappingModal.tsx`. */
export interface TabularInspection {
  fileName: string;
  fileKind: 'csv' | 'excel' | 'accdb';
  detectedEncoding: string;
  encodingRepaired: boolean;
  sheets: SheetPreview[];
}

/** Einzelne Feldänderung innerhalb einer Smart-Merge-Vorschau zwischen Outlook-Bestand und Importkontakt. */
export interface MergeDiff {
  field: string;
  label: string;
  before: string;
  after: string;
  action: 'keep' | 'add' | 'update';
}

/** Gesicherter Ausgangszustand eines aktualisierten Outlook-Kontakts für das 1-Klick-Undo. */
export interface SyncUndoRecord {
  outlookId: string;
  displayName: string;
  previousPayload: Record<string, unknown>;
}

/** Persistierter Verlaufseintrag eines abgeschlossenen Outlook-Imports inklusive Undo-Daten und vCard-Backup. */
export interface ImportHistoryEntry {
  id: string;
  timestamp: string;
  sourceFiles: string[];
  folderName: string;
  mode: 'live' | 'local-outlook' | 'demo';
  report: SyncReport;
  createdOutlookIds: string[];
  updatedSnapshots: SyncUndoRecord[];
  backupVCard: string;
  undone?: boolean;
}
