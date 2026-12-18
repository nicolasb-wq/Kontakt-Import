import type { Contact, DuplicateMatch, OutlookExistingContact } from './types.js';
import { phoneComparisonKey } from './normalize.js';

function nameKey(firstName?: string, lastName?: string, company?: string): string {
  const fn = (firstName ?? '').trim().toLowerCase();
  const ln = (lastName ?? '').trim().toLowerCase();
  if (!fn && !ln) return '';
  const comp = (company ?? '').trim().toLowerCase();
  return `${fn}|${ln}|${comp}`;
}

function simpleNameKey(firstName?: string, lastName?: string): string {
  const fn = (firstName ?? '').trim().toLowerCase();
  const ln = (lastName ?? '').trim().toLowerCase();
  if (!fn || !ln) return '';
  return `${fn}|${ln}`;
}

/**
 * Erkennt Duplikate sowohl innerhalb der hochgeladenen Kontakte
 * als auch gegen bereits vorhandene Outlook-Kontakte.
 */
export function detectDuplicates(
  contacts: Contact[],
  outlookContacts: OutlookExistingContact[] = [],
): Contact[] {
  const outlookByEmail = new Map<string, OutlookExistingContact>();
  const outlookByPhone = new Map<string, OutlookExistingContact>();
  const outlookByName = new Map<string, OutlookExistingContact>();

  for (const oc of outlookContacts) {
    for (const e of oc.emailAddresses ?? []) {
      const addr = e.address?.trim().toLowerCase();
      if (addr && !outlookByEmail.has(addr)) {
        outlookByEmail.set(addr, oc);
      }
    }
    const allPhones = [
      oc.mobilePhone,
      ...(oc.businessPhones ?? []),
      ...(oc.homePhones ?? []),
    ].filter((p): p is string => Boolean(p));
    for (const p of allPhones) {
      const key = phoneComparisonKey(p);
      if (key.length >= 6 && !outlookByPhone.has(key)) {
        outlookByPhone.set(key, oc);
      }
    }
    const nk = simpleNameKey(oc.givenName, oc.surname);
    if (nk && !outlookByName.has(nk)) {
      outlookByName.set(nk, oc);
    }
  }

  const seenEmail = new Map<string, Contact>();
  const seenPhone = new Map<string, Contact>();
  const seenName = new Map<string, Contact>();

  return contacts.map((contact) => {
    let match: DuplicateMatch | undefined;

    // 1. Zuerst gegen bestehende Outlook-Kontakte prüfen (höchste Priorität für Update/Skip)
    for (const e of contact.emails) {
      const found = outlookByEmail.get(e.address.toLowerCase());
      if (found) {
        match = {
          source: 'outlook',
          matchedId: found.id,
          matchedName: found.displayName || e.address,
          reason: 'email',
        };
        break;
      }
    }

    if (!match) {
      for (const p of contact.phones) {
        const key = phoneComparisonKey(p.number);
        if (key.length >= 6) {
          const found = outlookByPhone.get(key);
          if (found) {
            match = {
              source: 'outlook',
              matchedId: found.id,
              matchedName: found.displayName || p.number,
              reason: 'phone',
            };
            break;
          }
        }
      }
    }

    if (!match) {
      const nk = simpleNameKey(contact.firstName, contact.lastName);
      if (nk) {
        const found = outlookByName.get(nk);
        if (found) {
          match = {
            source: 'outlook',
            matchedId: found.id,
            matchedName: found.displayName,
            reason: 'name',
          };
        }
      }
    }

    // 2. Falls kein Outlook-Treffer, innerhalb der Datei(en) prüfen
    if (!match) {
      for (const e of contact.emails) {
        const found = seenEmail.get(e.address.toLowerCase());
        if (found) {
          match = {
            source: 'file',
            matchedId: found.id,
            matchedName: found.displayName,
            reason: 'email',
          };
          break;
        }
      }
    }

    if (!match) {
      for (const p of contact.phones) {
        const key = phoneComparisonKey(p.number);
        if (key.length >= 6) {
          const found = seenPhone.get(key);
          if (found) {
            match = {
              source: 'file',
              matchedId: found.id,
              matchedName: found.displayName,
              reason: 'phone',
            };
            break;
          }
        }
      }
    }

    if (!match) {
      const nk = nameKey(contact.firstName, contact.lastName, contact.company);
      if (nk) {
        const found = seenName.get(nk);
        if (found) {
          match = {
            source: 'file',
            matchedId: found.id,
            matchedName: found.displayName,
            reason: 'name',
          };
        }
      }
    }

    // Für nachfolgende Kontakte registrieren
    for (const e of contact.emails) {
      const key = e.address.toLowerCase();
      if (!seenEmail.has(key)) seenEmail.set(key, contact);
    }
    for (const p of contact.phones) {
      const key = phoneComparisonKey(p.number);
      if (key.length >= 6 && !seenPhone.has(key)) seenPhone.set(key, contact);
    }
    const nk = nameKey(contact.firstName, contact.lastName, contact.company);
    if (nk && !seenName.has(nk)) seenName.set(nk, contact);

    // Standard-Aktion bei Duplikaten: "skip" bei Datei-Duplikat, "update" bei Outlook-Duplikat
    const nextAction = match
      ? contact.duplicate?.matchedId === match.matchedId
        ? contact.duplicateAction
        : match.source === 'outlook'
          ? 'update'
          : 'skip'
      : 'create';

    return {
      ...contact,
      duplicate: match,
      duplicateAction: nextAction,
    };
  });
}

export interface CompanyGroup {
  company: string;
  contacts: Contact[];
}

/**
 * Gruppiert Kontakte alphabetisch nach Firma (Kontakte ohne Firma am Ende).
 */
export function groupContactsByCompany(
  contacts: Contact[],
  noCompanyLabel = 'Ohne Firma',
): CompanyGroup[] {
  const map = new Map<string, Contact[]>();
  for (const c of contacts) {
    const key = c.company?.trim() || '';
    const list = map.get(key) ?? [];
    list.push(c);
    map.set(key, list);
  }

  return Array.from(map.entries())
    .sort(([a], [b]) => {
      if (!a && b) return 1;
      if (a && !b) return -1;
      return a.localeCompare(b, 'de');
    })
    .map(([key, list]) => ({
      company: key || noCompanyLabel,
      contacts: [...list].sort((x, y) =>
        (x.lastName || x.displayName).localeCompare(y.lastName || y.displayName, 'de'),
      ),
    }));
}
