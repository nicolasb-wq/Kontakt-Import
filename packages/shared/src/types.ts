export type PhoneType = 'mobile' | 'business' | 'home' | 'other';
export type AddressType = 'business' | 'home' | 'other';
export type DuplicateAction = 'skip' | 'update' | 'create';
export type DuplicateSource = 'file' | 'outlook';
export type VCardVersion = '2.1' | '3.0' | '4.0';

export type MappableField =
  | 'ignore'
  | 'title'
  | 'firstName'
  | 'middleName'
  | 'lastName'
  | 'fullName'
  | 'company'
  | 'department'
  | 'jobTitle'
  | 'email'
  | 'email2'
  | 'mobile'
  | 'businessPhone'
  | 'homePhone'
  | 'street'
  | 'postalCode'
  | 'city'
  | 'state'
  | 'country'
  | 'website'
  | 'birthday'
  | 'notes'
  | 'categories'
  | 'photoUrl';

export interface ContactEmail {
  address: string;
  name?: string;
}

export interface ContactPhone {
  number: string;
  type: PhoneType;
}

export interface ContactAddress {
  type: AddressType;
  street?: string;
  postalCode?: string;
  city?: string;
  state?: string;
  country?: string;
}

export interface DuplicateMatch {
  source: DuplicateSource;
  matchedId: string;
  matchedName: string;
  reason: 'email' | 'phone' | 'name';
}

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

  // Organisation
  company?: string;
  department?: string;
  jobTitle?: string;

  // Kommunikationsdaten (erweitert für Outlook)
  emails: ContactEmail[];
  phones: ContactPhone[];
  addresses: ContactAddress[];
  website?: string;

  // Profilfoto (URI oder Base64-Daten)
  photoUrl?: string;
  photoBase64?: string;

  // Zusätzliche Outlook-Felder
  birthday?: string; // YYYY-MM-DD
  notes?: string;
  categories: string[];

  // Qualität & Duplikate
  warnings: string[];
  duplicate?: DuplicateMatch;
  duplicateAction: DuplicateAction;
}

export interface OutlookFolder {
  id: string;
  displayName: string;
  isDefault?: boolean;
}

export interface GraphAddress {
  street?: string;
  city?: string;
  state?: string;
  postalCode?: string;
  countryOrRegion?: string;
}

export interface OutlookExistingContact {
  id: string;
  displayName: string;
  title?: string;
  givenName?: string;
  middleName?: string;
  surname?: string;
  companyName?: string;
  department?: string;
  jobTitle?: string;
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

export interface SyncProgress {
  current: number;
  total: number;
  currentName: string;
}

export interface SyncItemError {
  contactId: string;
  displayName: string;
  message: string;
}

export interface SyncReport {
  created: number;
  updated: number;
  skipped: number;
  errors: SyncItemError[];
  aborted?: boolean;
}

export type SupportedInputKind = 'structured' | 'unstructured' | 'image';

export interface ExtractResponse {
  contacts: Partial<Contact>[];
  mode: 'ai' | 'heuristic';
  warnings?: string[];
}

export interface MappingPreset {
  id: string;
  name: string;
  mapping: Record<string, MappableField>;
  createdAt: string;
}

export interface SheetPreview {
  sheetName: string;
  headers: string[];
  rows: string[][];
  rowCount: number;
  suggestedMapping: Record<number, MappableField>;
}

export interface TabularInspection {
  fileName: string;
  fileKind: 'csv' | 'excel' | 'accdb';
  detectedEncoding: string;
  encodingRepaired: boolean;
  sheets: SheetPreview[];
}

export interface MergeDiff {
  field: string;
  label: string;
  before: string;
  after: string;
  action: 'keep' | 'add' | 'update';
}

export interface SyncUndoRecord {
  outlookId: string;
  displayName: string;
  previousPayload: Record<string, unknown>;
}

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
