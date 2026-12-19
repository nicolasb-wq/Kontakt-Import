/**
 * @file merge.ts
 * @description Konvertierung bestehender Outlook-Kontakte in das interne Modell sowie
 * intelligenter Feld-für-Feld-Smart-Merge mit Änderungsprotokoll (Diff) und Undo-Snapshot.
 * Wichtig für Datenintegrität beim Aktualisieren von Bestands-Kontakten (verhindert Überschreiben
 * vorhandener Felder mit Leerwerten sowie Vermischung von Privat- und Geschäftsadressen).
 * Verknüpft `normalize.ts` mit `apps/desktop/src/services/graphClient.ts` (Sync/Rollback),
 * `apps/desktop/src/components/MergePreviewModal.tsx` (Diff-Ansicht) und
 * `apps/desktop/src/components/HistoryModal.tsx` (Outlook-Backup-Export via `outlookContactToInternal`).
 */

import { normalizeContact, phoneComparisonKey } from './normalize.js';
import type {
  Contact,
  ContactAddress,
  ContactPhone,
  GraphAddress,
  MergeDiff,
  OutlookExistingContact,
} from './types.js';

/**
 * Konvertiert eine Microsoft Graph-Adresse in das interne `ContactAddress`-Format.
 * @param addr Rohadresse aus Graph API oder lokalem Outlook COM.
 * @param type Zieltyp der Adresse (`business`, `home`, `other`).
 * @returns Bereinigte interne Adresse oder `null`, falls alle Felder leer sind.
 */
function graphAddrToInternal(
  addr: GraphAddress | undefined,
  type: ContactAddress['type'],
): ContactAddress | null {
  // Fehlende Adresse direkt mit null überspringen
  if (!addr) return null;
  // Komplett leere Adress-Objekte herausfiltern
  if (!addr.street && !addr.postalCode && !addr.city && !addr.state && !addr.countryOrRegion) {
    return null;
  }
  return {
    type,
    street: addr.street || undefined,
    postalCode: addr.postalCode || undefined,
    city: addr.city || undefined,
    state: addr.state || undefined,
    country: addr.countryOrRegion || undefined,
  };
}

/**
 * Konvertiert eine interne oder bestehende Adresse in das Microsoft Graph-Format.
 * @param addr Interne Kontaktadresse oder bestehende Graph-Adresse.
 * @returns Graph-konformes Adressobjekt oder `undefined`, falls leer.
 */
function internalAddrToGraph(addr?: ContactAddress | GraphAddress): GraphAddress | undefined {
  // Ohne Adressobjekt kein Graph-Block erzeugen
  if (!addr) return undefined;
  const countryOrRegion = 'type' in addr ? addr.country : addr.countryOrRegion;
  // Keine leeren Adressblöcke an Outlook senden
  if (!addr.street && !addr.city && !addr.state && !addr.postalCode && !countryOrRegion) {
    return undefined;
  }
  return {
    street: addr.street ?? '',
    city: addr.city ?? '',
    state: addr.state ?? '',
    postalCode: addr.postalCode ?? '',
    countryOrRegion: countryOrRegion ?? '',
  };
}

/**
 * Formatiert eine Adresse einzeilig für die Smart-Merge-Vorschau.
 * @param addr Beliebige Adresse.
 * @returns Kommagetrennte Zusammenfassung oder leerer String.
 */
function formatAddrSummary(addr?: GraphAddress | ContactAddress): string {
  // Leere Adressen als Leerstring darstellen
  if (!addr) return '';
  const country = 'type' in addr ? addr.country : addr.countryOrRegion;
  // Nicht-leere Ortsbestandteile (PLZ + Stadt) und Adressblöcke sauber mit Komma verbinden
  return [addr.street, [addr.postalCode, addr.city].filter(Boolean).join(' '), country]
    .filter(Boolean)
    .join(', ');
}

/**
 * Konvertiert einen bestehenden Outlook-Kontakt in unser internes Modell (für Backups & Export).
 * @param oc Bestehender Outlook-Kontakt aus Graph API oder lokalem Outlook COM.
 * @param sourceFile Optionale Herkunftsbezeichnung für das interne Modell.
 * @returns Normalisierter interner Kontakt.
 */
export function outlookContactToInternal(
  oc: OutlookExistingContact,
  sourceFile = 'Outlook-Backup',
): Contact {
  const phones: ContactPhone[] = [];
  // Optionale Mobilnummer als Typ `mobile` ergänzen
  if (oc.mobilePhone) phones.push({ number: oc.mobilePhone, type: 'mobile' });
  // Geschäftliche Nummern einzeln übernehmen
  for (const n of oc.businessPhones ?? []) phones.push({ number: n, type: 'business' });
  // Private Nummern einzeln übernehmen
  for (const n of oc.homePhones ?? []) phones.push({ number: n, type: 'home' });

  // Alle drei Outlook-Adresstypen gesammelt in interne Adressen überführen und leere Einträge ausfiltern
  const addresses: ContactAddress[] = [
    graphAddrToInternal(oc.businessAddress, 'business'),
    graphAddrToInternal(oc.homeAddress, 'home'),
    graphAddrToInternal(oc.otherAddress, 'other'),
  ].filter((a): a is ContactAddress => Boolean(a));

  return normalizeContact(
    {
      id: oc.id,
      title: oc.title,
      firstName: oc.givenName ?? '',
      middleName: oc.middleName,
      lastName: oc.surname ?? '',
      displayName: oc.displayName,
      nickName: oc.nickName,
      company: oc.companyName,
      department: oc.department,
      jobTitle: oc.jobTitle,
      profession: oc.profession,
      officeLocation: oc.officeLocation,
      spouseName: oc.spouseName,
      // Nur E-Mail-Einträge mit gesetzter Adresse übernehmen und ins interne ContactEmail-Format mappen
      emails: (oc.emailAddresses ?? [])
        .filter((e): e is { address: string; name?: string } => Boolean(e.address))
        .map((e) => ({ address: e.address, name: e.name })),
      phones,
      addresses,
      website: oc.businessHomePage,
      birthday: oc.birthday,
      notes: oc.personalNotes,
      categories: oc.categories ?? [],
    },
    sourceFile,
  );
}

/**
 * Führt einen neuen/importierten Kontakt Feld-für-Feld intelligent mit einem bestehenden
 * Outlook-Kontakt zusammen (Smart-Merge), ohne vorhandene Outlook-Werte mit leeren Feldern
 * zu überschreiben. Ordnet Adressen typgenau (`business`, `home`, `other`) zu und liefert
 * zusätzlich Diffs sowie ein vollständiges Previous-Snapshot für 1-Klick-Undo.
 * @param incoming Neu importierter Kontakt.
 * @param existing Bereits in Outlook vorhandener Kontakt.
 * @param extraCategories Zusätzliche Sammelkategorien aus dem Speicher-Schritt.
 * @returns Zusammengeführte Payload, Feld-Diffs und Vorher-Snapshot für Undo.
 */
export function mergeContactWithOutlook(
  incoming: Contact,
  existing: OutlookExistingContact,
  extraCategories: string[] = [],
): {
  mergedPayload: Record<string, unknown>;
  diffs: MergeDiff[];
  previousPayload: Record<string, unknown>;
} {
  const diffs: MergeDiff[] = [];

  // Ausgangszustand exakt festhalten, damit 1-Klick-Undo auch neu ergänzte Felder wieder entfernt
  const previousPayload: Record<string, unknown> = {
    title: existing.title ?? null,
    givenName: existing.givenName ?? null,
    middleName: existing.middleName ?? null,
    surname: existing.surname ?? null,
    displayName: existing.displayName,
    nickName: existing.nickName ?? null,
    companyName: existing.companyName ?? null,
    department: existing.department ?? null,
    jobTitle: existing.jobTitle ?? null,
    profession: existing.profession ?? null,
    officeLocation: existing.officeLocation ?? null,
    spouseName: existing.spouseName ?? null,
    emailAddresses: existing.emailAddresses ?? [],
    mobilePhone: existing.mobilePhone ?? null,
    businessPhones: existing.businessPhones ?? [],
    homePhones: existing.homePhones ?? [],
    businessAddress: existing.businessAddress ?? null,
    homeAddress: existing.homeAddress ?? null,
    otherAddress: existing.otherAddress ?? null,
    businessHomePage: existing.businessHomePage ?? null,
    birthday: existing.birthday ?? null,
    personalNotes: existing.personalNotes ?? null,
    categories: existing.categories ?? [],
  };

  /**
   * Vergleicht einen einzelnen Textwert und übernimmt neue Daten, ohne Bestehendes mit Leerwerten zu löschen.
   * @param field Technischer Graph-Feldname.
   * @param label Deutscher Anzeigename für die Vorschau in `MergePreviewModal.tsx`.
   * @param beforeVal Bestehender Wert in Outlook.
   * @param incomingVal Neuer Wert aus dem Importkontakt.
   * @returns Resultierender Feldwert oder `undefined`.
   */
  const pickScalar = (
    field: string,
    label: string,
    beforeVal?: string,
    incomingVal?: string,
  ): string | undefined => {
    const b = beforeVal?.trim() || '';
    const inc = incomingVal?.trim() || '';
    // Fall 1: Feld war in Outlook leer und wird durch den Import neu ergänzt
    if (!b && inc) {
      diffs.push({ field, label, before: '—', after: inc, action: 'add' });
      return inc;
    }
    // Fall 2: Beide Seiten gefüllt mit unterschiedlichem Inhalt -> Wert aktualisieren
    if (b && inc && b !== inc) {
      diffs.push({ field, label, before: b, after: inc, action: 'update' });
      return inc;
    }
    // Fall 3: Bestehender Wert bleibt unverändert erhalten (auch wenn Importfeld leer ist)
    if (b) {
      diffs.push({ field, label, before: b, after: b, action: 'keep' });
      return b;
    }
    return undefined;
  };

  const title = pickScalar('title', 'Titel', existing.title, incoming.title);
  const givenName = pickScalar('givenName', 'Vorname', existing.givenName, incoming.firstName);
  const middleName = pickScalar('middleName', 'Zweitname', existing.middleName, incoming.middleName);
  const surname = pickScalar('surname', 'Nachname', existing.surname, incoming.lastName);
  // Vollständigen Namen aus Vor-, Zweit- und Nachname zusammensetzen, damit Outlook sofort den vollen Namen listet
  const combinedMergedName = [givenName, middleName, surname]
    .map((part) => part?.trim())
    .filter(Boolean)
    .join(' ');
  const displayName = combinedMergedName || existing.displayName || incoming.displayName;
  const nickName = pickScalar('nickName', 'Spitzname', existing.nickName, incoming.nickName);
  const companyName = pickScalar('companyName', 'Firma', existing.companyName, incoming.company);
  const department = pickScalar('department', 'Abteilung', existing.department, incoming.department);
  const jobTitle = pickScalar('jobTitle', 'Position', existing.jobTitle, incoming.jobTitle);
  const profession = pickScalar(
    'profession',
    'Beruf / Beschäftigung',
    existing.profession,
    incoming.profession,
  );
  const officeLocation = pickScalar(
    'officeLocation',
    'Büro / Standort',
    existing.officeLocation,
    incoming.officeLocation,
  );
  const spouseName = pickScalar(
    'spouseName',
    'Ehepartner / Partner',
    existing.spouseName,
    incoming.spouseName,
  );
  const businessHomePage = pickScalar(
    'businessHomePage',
    'Website',
    existing.businessHomePage,
    incoming.website,
  );

  // Bestehende E-Mail-Adressen kleingeschrieben in ein Set sammeln, um Duplikate zu vermeiden
  const existingEmailSet = new Set(
    (existing.emailAddresses ?? [])
      .map((e) => (e.address ?? '').trim().toLowerCase())
      .filter(Boolean),
  );
  // Bestehende Outlook-E-Mails als Basis für die zusammengeführte Liste beibehalten (Microsoft Graph erlaubt max. 3)
  const mergedEmails: Array<{ address: string; name?: string }> = [
    ...(existing.emailAddresses ?? [])
      .filter((e) => e.address)
      .map((e) => ({ address: e.address!, name: e.name || displayName })),
  ];
  // Neue E-Mail-Adressen bis zum Limit von 3 ergänzen
  for (const inc of incoming.emails) {
    const key = inc.address.trim().toLowerCase();
    // Nur noch nicht vorhandene Adressen hinzufügen, solange das Graph-Limit von 3 nicht erreicht ist
    if (key && !existingEmailSet.has(key) && mergedEmails.length < 3) {
      existingEmailSet.add(key);
      mergedEmails.push({ address: inc.address, name: inc.name || displayName });
    }
  }
  // Vorher-/Nachher-Listen für den Diff-Eintrag zusammenbauen
  const beforeEmailsStr = (existing.emailAddresses ?? [])
    .map((e) => e.address)
    .filter(Boolean)
    .join(', ');
  const afterEmailsStr = mergedEmails.map((e) => e.address).join(', ');
  // Diff nur protokollieren, wenn sich die E-Mail-Liste tatsächlich erweitert hat
  if (afterEmailsStr !== beforeEmailsStr) {
    diffs.push({
      field: 'emailAddresses',
      label: 'E-Mail-Adressen',
      before: beforeEmailsStr || '—',
      after: afterEmailsStr,
      action: beforeEmailsStr ? 'update' : 'add',
    });
  }

  // Erste Mobilnummer des Importkontakts ermitteln und mit Outlook-Mobilnummer abgleichen
  const incomingMobile = incoming.phones.find((p) => p.type === 'mobile')?.number;
  const mobilePhone = pickScalar('mobilePhone', 'Mobil', existing.mobilePhone, incomingMobile);

  /**
   * Kombiniert geschäftliche bzw. private Telefonlisten anhand normalisierter Ziffernschlüssel (max. 2).
   * @param field Technischer Graph-Feldname (`businessPhones` oder `homePhones`).
   * @param label Deutscher Anzeigename für die Merge-Vorschau.
   * @param existingList Bereits in Outlook hinterlegte Rufnummern.
   * @param incomingList Neue Rufnummern aus dem Importkontakt.
   * @returns Deduplizierte Rufnummernliste (maximal 2 Einträge gemäß Graph-Limit).
   */
  const mergePhoneList = (
    field: string,
    label: string,
    existingList: string[] = [],
    incomingList: string[] = [],
  ) => {
    // Vorhandene Nummern über normierte Vergleichsschlüssel gegen Format-Duplikate schützen
    const seen = new Set(existingList.map((p) => phoneComparisonKey(p)).filter(Boolean));
    const merged = [...existingList];
    // Nur noch nicht vorhandene Rufnummern bis zum Graph-Limit von 2 ergänzen
    for (const num of incomingList) {
      const k = phoneComparisonKey(num);
      // Prüfen, ob Schlüssel gültig, neu und noch innerhalb des 2-Nummern-Limits ist
      if (k && !seen.has(k) && merged.length < 2) {
        seen.add(k);
        merged.push(num);
      }
    }
    // Änderungen an der Rufnummernliste für die Merge-Vorschau aufzeichnen
    if (merged.join(', ') !== existingList.join(', ')) {
      diffs.push({
        field,
        label,
        before: existingList.join(', ') || '—',
        after: merged.join(', '),
        action: existingList.length ? 'update' : 'add',
      });
    }
    return merged;
  };

  // Geschäfts- und sonstige Telefonnummern herausfiltern und zusammenführen
  const businessPhones = mergePhoneList(
    'businessPhones',
    'Telefon (Geschäft)',
    existing.businessPhones ?? [],
    incoming.phones.filter((p) => p.type === 'business' || p.type === 'other').map((p) => p.number),
  );
  // Private Telefonnummern herausfiltern und zusammenführen
  const homePhones = mergePhoneList(
    'homePhones',
    'Telefon (Privat)',
    existing.homePhones ?? [],
    incoming.phones.filter((p) => p.type === 'home').map((p) => p.number),
  );

  /**
   * Führt eine Adresse genau ihrem Typ (`business`, `home`, `other`) entsprechend zusammen,
   * sodass Privatadressen niemals versehentlich ins Geschäftsadressen-Feld geraten.
   * @param field Ziel-Adressfeld in Microsoft Graph.
   * @param label Deutscher Anzeigename für den Diff.
   * @param existingAddr Bestehende Graph-Adresse.
   * @param incomingAddr Importierte Adresse gleichen Typs.
   * @returns Zusammengeführtes Graph-Adressobjekt oder `undefined`.
   */
  const mergeTypedAddress = (
    field: 'businessAddress' | 'homeAddress' | 'otherAddress',
    label: string,
    existingAddr: GraphAddress | undefined,
    incomingAddr: ContactAddress | undefined,
  ): GraphAddress | undefined => {
    // Wenn weder Bestand noch Import eine Adresse dieses Typs haben, Feld auslassen
    if (!existingAddr && !incomingAddr) return undefined;
    const merged: GraphAddress = {
      street: existingAddr?.street || incomingAddr?.street || '',
      postalCode: existingAddr?.postalCode || incomingAddr?.postalCode || '',
      city: existingAddr?.city || incomingAddr?.city || '',
      state: existingAddr?.state || incomingAddr?.state || '',
      countryOrRegion: existingAddr?.countryOrRegion || incomingAddr?.country || '',
    };
    const beforeStr = formatAddrSummary(existingAddr);
    const afterStr = formatAddrSummary(merged);
    // Diff nur protokollieren, wenn sich die Adresszusammenfassung tatsächlich geändert hat
    if (afterStr && afterStr !== beforeStr) {
      diffs.push({
        field,
        label,
        before: beforeStr || '—',
        after: afterStr,
        action: beforeStr ? 'update' : 'add',
      });
    }
    return internalAddrToGraph(merged);
  };

  // Eingehende Adressen strikt nach Adresstyp trennen
  const incBizAddr = incoming.addresses.find((a) => a.type === 'business');
  const incHomeAddr = incoming.addresses.find((a) => a.type === 'home');
  const incOtherAddr = incoming.addresses.find((a) => a.type === 'other');

  const businessAddress = mergeTypedAddress(
    'businessAddress',
    'Geschäftsadresse',
    existing.businessAddress,
    incBizAddr,
  );
  const homeAddress = mergeTypedAddress(
    'homeAddress',
    'Privatadresse',
    existing.homeAddress,
    incHomeAddr,
  );
  const otherAddress = mergeTypedAddress(
    'otherAddress',
    'Weitere Adresse',
    existing.otherAddress,
    incOtherAddr,
  );

  // Geburtstag zusammenführen (ISO-Datumsteil vergleichen)
  const existingBday = existing.birthday ? existing.birthday.slice(0, 10) : undefined;
  const mergedBday = pickScalar('birthday', 'Geburtstag', existingBday, incoming.birthday);

  // Notizen sinnvoll anhängen statt vorhandene Notizen zu überschreiben
  let personalNotes = existing.personalNotes?.trim() || undefined;
  const incNote = incoming.notes?.trim();
  // Neue Notiz nur anhängen, wenn sie nicht bereits wörtlich in den bestehenden Notizen steht
  if (incNote && (!personalNotes || !personalNotes.includes(incNote))) {
    const nextNotes = personalNotes ? `${personalNotes}\n\n${incNote}` : incNote;
    diffs.push({
      field: 'personalNotes',
      label: 'Notizen',
      before: personalNotes || '—',
      after: nextNotes,
      action: personalNotes ? 'update' : 'add',
    });
    personalNotes = nextNotes;
  }

  // Kategorien aus Bestand, Importkontakt und Zusatz-Tags bereinigen, filtern und dedupliziert vereinen
  const categories = Array.from(
    new Set(
      [...(existing.categories ?? []), ...incoming.categories, ...extraCategories]
        .map((c) => c.trim())
        .filter(Boolean),
    ),
  );
  // Kategorien-Diff nur erfassen, wenn neue Kategorien hinzugekommen sind
  if (categories.join(', ') !== (existing.categories ?? []).join(', ')) {
    diffs.push({
      field: 'categories',
      label: 'Kategorien',
      before: (existing.categories ?? []).join(', ') || '—',
      after: categories.join(', '),
      action: existing.categories?.length ? 'update' : 'add',
    });
  }

  const rawPayload: Record<string, unknown> = {
    title,
    givenName,
    middleName,
    surname,
    displayName,
    fileAs: displayName,
    nickName,
    companyName,
    department,
    jobTitle,
    profession,
    officeLocation,
    spouseName,
    emailAddresses: mergedEmails,
    mobilePhone,
    businessPhones,
    homePhones,
    businessAddress,
    homeAddress,
    otherAddress,
    businessHomePage,
    birthday: mergedBday ? `${mergedBday}T00:00:00Z` : undefined,
    personalNotes,
    categories,
  };

  // Unbelegte Felder (`undefined`) entfernen, damit Outlook bestehende Felder nicht leert
  const mergedPayload = Object.fromEntries(
    Object.entries(rawPayload).filter(([, v]) => v !== undefined),
  );

  return { mergedPayload, diffs, previousPayload };
}
