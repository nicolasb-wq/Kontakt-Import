export type PhoneType = 'mobile' | 'business' | 'home' | 'other';
export type AddressType = 'business' | 'home' | 'other';
export type DuplicateAction = 'skip' | 'update' | 'create';
export type DuplicateSource = 'file' | 'outlook';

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

export interface OutlookExistingContact {
  id: string;
  displayName: string;
  givenName?: string;
  surname?: string;
  companyName?: string;
  emailAddresses?: Array<{ address?: string; name?: string }>;
  mobilePhone?: string;
  businessPhones?: string[];
  homePhones?: string[];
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
}

export type SupportedInputKind = 'structured' | 'unstructured' | 'image';

export interface ExtractResponse {
  contacts: Partial<Contact>[];
  mode: 'ai' | 'heuristic';
  warnings?: string[];
}
