/**
 * @file dedupe.ts
 * @description Dublettenerkennung und Firmengruppierung für importierte Kontakte.
 * Vergleicht neue Kontakte sowohl gegen bereits in Outlook bestehende Einträge (höchste Priorität)
 * als auch gegen vorangegangene Kontakte derselben Import-Sitzung anhand von E-Mail, normierter
 * Telefonnummer (`phoneComparisonKey` aus `normalize.ts`) und Name.
 * Wichtig zur Vermeidung doppelter Outlook-Kontakte und für die strukturierte Anzeige in `apps/desktop`:
 * `detectDuplicates` wird zentral in `apps/desktop/src/App.tsx` aufgerufen, `groupContactsByCompany`
 * dient der Unternehmensansicht in `apps/desktop/src/components/ReviewStep.tsx`.
 */

import type { Contact, DuplicateMatch, OutlookExistingContact } from './types.js';
import { phoneComparisonKey } from './normalize.js';

/**
 * Bildet einen Vergleichsschlüssel aus Vorname, Nachname und Firma für die dateiinterne Dublettenprüfung.
 * Bezieht die Firma ein, damit zwei gleichnamige Personen in unterschiedlichen Firmen nicht verwechselt werden.
 * @param firstName Vorname.
 * @param lastName Nachname.
 * @param company Optionaler Firmenname.
 * @returns Normierter Schlüssel `"vorname|nachname|firma"` oder `''`, falls weder Vor- noch Nachname vorliegt.
 */
function nameKey(firstName?: string, lastName?: string, company?: string): string {
  const fn = (firstName ?? '').trim().toLowerCase();
  const ln = (lastName ?? '').trim().toLowerCase();
  // Ohne jeglichen Personennamen darf kein Namensschlüssel gebildet werden (Vermeidung von Fehl-Treffern)
  if (!fn && !ln) return '';
  const comp = (company ?? '').trim().toLowerCase();
  return `${fn}|${ln}|${comp}`;
}

/**
 * Bildet einen vereinfachten Namensschlüssel (`"vorname|nachname"`) für den Abgleich mit Outlook.
 * Erfordert sowohl Vor- als auch Nachnamen, um bei unvollständigen Kontakten keine falschen Updates auszulösen.
 * @param firstName Vorname.
 * @param lastName Nachname.
 * @returns Normierter Schlüssel `"vorname|nachname"` oder `''`.
 */
function simpleNameKey(firstName?: string, lastName?: string): string {
  const fn = (firstName ?? '').trim().toLowerCase();
  const ln = (lastName ?? '').trim().toLowerCase();
  // Beide Namensbestandteile müssen gefüllt sein, um im Outlook-Abgleich sicher zu matchen
  if (!fn || !ln) return '';
  return `${fn}|${ln}`;
}

/**
 * Erkennt Duplikate sowohl innerhalb der hochgeladenen Kontakte
 * als auch gegen bereits vorhandene Outlook-Kontakte.
 * Setzt `duplicate` sowie die sinnvolle Standard-Aktion (`duplicateAction`: `'update'` bei Outlook-Treffern,
 * `'skip'` bei Dateiduplikaten, `'create'` bei neuen Kontakten), sofern der Nutzer für denselben Treffer
 * noch keine abweichende Aktion gewählt hat.
 * @param contacts Liste der importierten und normalisierten Kontakte.
 * @param outlookContacts Bereits im Zielordner vorhandene Outlook-Kontakte (optional).
 * @returns Neue Kontaktliste mit aktualisierten Duplikat-Metadaten.
 */
export function detectDuplicates(
  contacts: Contact[],
  outlookContacts: OutlookExistingContact[] = [],
): Contact[] {
  const outlookByEmail = new Map<string, OutlookExistingContact>();
  const outlookByPhone = new Map<string, OutlookExistingContact>();
  const outlookByName = new Map<string, OutlookExistingContact>();

  // Alle vorhandenen Outlook-Kontakte vorab in schnelle Lookup-Maps nach E-Mail, Telefon und Name indizieren
  for (const oc of outlookContacts) {
    // Jede E-Mail-Adresse des Outlook-Kontakts kleingeschrieben als Primärschlüssel registrieren
    for (const e of oc.emailAddresses ?? []) {
      const addr = e.address?.trim().toLowerCase();
      // Ersten Treffer beibehalten, um deterministisches Matching zu gewährleisten
      if (addr && !outlookByEmail.has(addr)) {
        outlookByEmail.set(addr, oc);
      }
    }
    // Mobil-, Geschäfts- und Privatnummern zusammenführen und leere Einträge herausfiltern
    const allPhones = [
      oc.mobilePhone,
      ...(oc.businessPhones ?? []),
      ...(oc.homePhones ?? []),
    ].filter((p): p is string => Boolean(p));
    // Jede Nummer über phoneComparisonKey normalisieren und indizieren
    for (const p of allPhones) {
      const key = phoneComparisonKey(p);
      // Kurze Durchwahlen (< 6 Ziffern) ausschließen, um Fehl-Matches zu vermeiden
      if (key.length >= 6 && !outlookByPhone.has(key)) {
        outlookByPhone.set(key, oc);
      }
    }
    const nk = simpleNameKey(oc.givenName, oc.surname);
    // Vollständigen Namen indizieren, falls vorhanden und noch nicht belegt
    if (nk && !outlookByName.has(nk)) {
      outlookByName.set(nk, oc);
    }
  }

  const seenEmail = new Map<string, Contact>();
  const seenPhone = new Map<string, Contact>();
  const seenName = new Map<string, Contact>();

  // Jeden importierten Kontakt sequentiell prüfen: zuerst Outlook-Bestand, dann bereits gesehene Import-Kontakte
  return contacts.map((contact) => {
    let match: DuplicateMatch | undefined;

    // 1. Zuerst gegen bestehende Outlook-Kontakte prüfen (höchste Priorität für Update/Skip)
    for (const e of contact.emails) {
      const found = outlookByEmail.get(e.address.toLowerCase());
      // Sobald eine E-Mail in Outlook existiert, Abgleich beenden und Treffer festhalten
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

    // Falls kein E-Mail-Treffer in Outlook vorlag, über normierte Telefonnummern suchen
    if (!match) {
      // Alle Rufnummern des Kontakts gegen die Outlook-Telefon-Map prüfen
      for (const p of contact.phones) {
        const key = phoneComparisonKey(p.number);
        // Nur ausreichend lange Rufnummern vergleichen
        if (key.length >= 6) {
          const found = outlookByPhone.get(key);
          // Bei Treffer Outlook-Match über Telefonnummer hinterlegen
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

    // Falls weder E-Mail noch Telefon passten, exakten Vor-/Nachnamen in Outlook abgleichen
    if (!match) {
      const nk = simpleNameKey(contact.firstName, contact.lastName);
      // Nur bei gefülltem Vor- und Nachnamen nachschlagen
      if (nk) {
        const found = outlookByName.get(nk);
        // Treffer über Namen im Outlook-Bestand vermerken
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

    // 2. Falls kein Outlook-Treffer, innerhalb der Datei(en) anhand bereits verarbeiteter Kontakte prüfen
    if (!match) {
      // Alle E-Mail-Adressen gegen zuvor gesehene Import-Kontakte testen
      for (const e of contact.emails) {
        const found = seenEmail.get(e.address.toLowerCase());
        // Doppelte E-Mail innerhalb derselben Importliste markieren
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

    // Falls dateiintern keine E-Mail doppelt war, Rufnummern vergleichen
    if (!match) {
      // Alle Telefonnummern des Kontakts gegen bereits gesehene Import-Nummern prüfen
      for (const p of contact.phones) {
        const key = phoneComparisonKey(p.number);
        // Kurze Nummern erneut ignorieren, um Verwechslungen mit internen Nebenstellen zu verhindern
        if (key.length >= 6) {
          const found = seenPhone.get(key);
          // Doppelte Telefonnummer innerhalb der Importdateien markieren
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

    // Letzte Stufe für dateiinterne Duplikate: Kombination aus Vorname, Nachname und Firma
    if (!match) {
      const nk = nameKey(contact.firstName, contact.lastName, contact.company);
      // Nur bei verwertbarem Namensschlüssel prüfen
      if (nk) {
        const found = seenName.get(nk);
        // Treffer als Datei-Duplikat über Name+Firma speichern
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

    // Aktuellen Kontakt für nachfolgende Kontakte in derselben Liste registrieren
    for (const e of contact.emails) {
      const key = e.address.toLowerCase();
      // Nur erste Referenz pro E-Mail hinterlegen, damit Folgeduplikate auf den Erstkontakt zeigen
      if (!seenEmail.has(key)) seenEmail.set(key, contact);
    }
    // Telefonnummern des aktuellen Kontakts für spätere Einträge vormerken
    for (const p of contact.phones) {
      const key = phoneComparisonKey(p.number);
      // Nur valide Vergleichsschlüssel ab 6 Ziffern speichern
      if (key.length >= 6 && !seenPhone.has(key)) seenPhone.set(key, contact);
    }
    const nk = nameKey(contact.firstName, contact.lastName, contact.company);
    // Name+Firma-Schlüssel vormerken, falls noch nicht registriert
    if (nk && !seenName.has(nk)) seenName.set(nk, contact);

    // Standard-Aktion bei Duplikaten: "skip" bei Datei-Duplikat, "update" bei Outlook-Duplikat;
    // bestehende Benutzerentscheidung bleibt erhalten, solange derselbe Treffer vorliegt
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

/** Gruppiertes Firmen-Container-Objekt für die Unternehmensansicht im Prüfschritt (`ReviewStep.tsx`). */
export interface CompanyGroup {
  company: string;
  contacts: Contact[];
}

/**
 * Gruppiert Kontakte alphabetisch nach Firma (Kontakte ohne Firma am Ende).
 * Innerhalb jeder Gruppe werden Kontakte zusätzlich nach Nachname bzw. Anzeigename sortiert.
 * @param contacts Liste der Kontakte.
 * @param noCompanyLabel Beschriftung für Kontakte ohne Firmenangabe (Standard: `'Ohne Firma'`).
 * @returns Nach Firmennamen sortierte Gruppenliste.
 */
export function groupContactsByCompany(
  contacts: Contact[],
  noCompanyLabel = 'Ohne Firma',
): CompanyGroup[] {
  const map = new Map<string, Contact[]>();
  // Jeden Kontakt anhand des getrimmten Firmennamens in die zugehörige Gruppenliste einsortieren
  for (const c of contacts) {
    const key = c.company?.trim() || '';
    const list = map.get(key) ?? [];
    list.push(c);
    map.set(key, list);
  }

  // Gruppen nach Firmennamen (deutsches Alphabet) sortieren und Kontakte ohne Firma ans Ende stellen
  return Array.from(map.entries())
    .sort(([a], [b]) => {
      // Leerer Schlüssel ("Ohne Firma") wird stets hinter benannte Firmen einsortiert
      if (!a && b) return 1;
      // Benannte Firmen werden vor leeren Schlüsseln einsortiert
      if (a && !b) return -1;
      return a.localeCompare(b, 'de');
    })
    // Gruppenobjekte erzeugen und Kontakte innerhalb jeder Firma stabil nach Nachname sortieren
    .map(([key, list]) => ({
      company: key || noCompanyLabel,
      contacts: [...list].sort((x, y) =>
        (x.lastName || x.displayName).localeCompare(y.lastName || y.displayName, 'de'),
      ),
    }));
}
