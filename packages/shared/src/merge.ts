import { normalizeContact, phoneComparisonKey } from './normalize.js';
import type {
  Contact,
  ContactAddress,
  ContactPhone,
  GraphAddress,
  MergeDiff,
  OutlookExistingContact,
} from './types.js';

function graphAddrToInternal(
  addr: GraphAddress | undefined,
  type: ContactAddress['type'],
): ContactAddress | null {
  if (!addr) return null;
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

function internalAddrToGraph(addr?: ContactAddress | GraphAddress): GraphAddress | undefined {
  if (!addr) return undefined;
  const countryOrRegion = 'type' in addr ? addr.country : addr.countryOrRegion;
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

function formatAddrSummary(addr?: GraphAddress | ContactAddress): string {
  if (!addr) return '';
  const country = 'type' in addr ? addr.country : addr.countryOrRegion;
  return [addr.street, [addr.postalCode, addr.city].filter(Boolean).join(' '), country]
    .filter(Boolean)
    .join(', ');
}

/**
 * Konvertiert einen bestehenden Outlook-Kontakt in unser internes Modell (für Backups & Export).
 */
export function outlookContactToInternal(
  oc: OutlookExistingContact,
  sourceFile = 'Outlook-Backup',
): Contact {
  const phones: ContactPhone[] = [];
  if (oc.mobilePhone) phones.push({ number: oc.mobilePhone, type: 'mobile' });
  for (const n of oc.businessPhones ?? []) phones.push({ number: n, type: 'business' });
  for (const n of oc.homePhones ?? []) phones.push({ number: n, type: 'home' });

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
      company: oc.companyName,
      department: oc.department,
      jobTitle: oc.jobTitle,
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
 * zu überschreiben. Liefert zusätzlich Diffs und ein Previous-Snapshot für 1-Klick-Undo.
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

  const previousPayload: Record<string, unknown> = {
    title: existing.title ?? null,
    givenName: existing.givenName ?? null,
    middleName: existing.middleName ?? null,
    surname: existing.surname ?? null,
    displayName: existing.displayName,
    companyName: existing.companyName ?? null,
    department: existing.department ?? null,
    jobTitle: existing.jobTitle ?? null,
    emailAddresses: existing.emailAddresses ?? [],
    mobilePhone: existing.mobilePhone ?? null,
    businessPhones: existing.businessPhones ?? [],
    homePhones: existing.homePhones ?? [],
    businessAddress: existing.businessAddress ?? null,
    homeAddress: existing.homeAddress ?? null,
    businessHomePage: existing.businessHomePage ?? null,
    birthday: existing.birthday ?? null,
    personalNotes: existing.personalNotes ?? null,
    categories: existing.categories ?? [],
  };

  const pickScalar = (
    field: string,
    label: string,
    beforeVal?: string,
    incomingVal?: string,
  ): string | undefined => {
    const b = beforeVal?.trim() || '';
    const inc = incomingVal?.trim() || '';
    if (!b && inc) {
      diffs.push({ field, label, before: '—', after: inc, action: 'add' });
      return inc;
    }
    if (b && inc && b !== inc) {
      diffs.push({ field, label, before: b, after: inc, action: 'update' });
      return inc;
    }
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
  const displayName = existing.displayName || incoming.displayName;
  const companyName = pickScalar('companyName', 'Firma', existing.companyName, incoming.company);
  const department = pickScalar('department', 'Abteilung', existing.department, incoming.department);
  const jobTitle = pickScalar('jobTitle', 'Position', existing.jobTitle, incoming.jobTitle);
  const businessHomePage = pickScalar(
    'businessHomePage',
    'Website',
    existing.businessHomePage,
    incoming.website,
  );

  // Emails kombinieren (max 3 für Microsoft Graph)
  const existingEmailSet = new Set(
    (existing.emailAddresses ?? []).map((e) => (e.address ?? '').trim().toLowerCase()).filter(Boolean),
  );
  const mergedEmails: Array<{ address: string; name?: string }> = [
    ...(existing.emailAddresses ?? [])
      .filter((e) => e.address)
      .map((e) => ({ address: e.address!, name: e.name || displayName })),
  ];
  for (const inc of incoming.emails) {
    const key = inc.address.trim().toLowerCase();
    if (key && !existingEmailSet.has(key) && mergedEmails.length < 3) {
      existingEmailSet.add(key);
      mergedEmails.push({ address: inc.address, name: inc.name || displayName });
    }
  }
  const beforeEmailsStr = (existing.emailAddresses ?? []).map((e) => e.address).filter(Boolean).join(', ');
  const afterEmailsStr = mergedEmails.map((e) => e.address).join(', ');
  if (afterEmailsStr !== beforeEmailsStr) {
    diffs.push({
      field: 'emailAddresses',
      label: 'E-Mail-Adressen',
      before: beforeEmailsStr || '—',
      after: afterEmailsStr,
      action: beforeEmailsStr ? 'update' : 'add',
    });
  }

  // Mobiltelefon
  const incomingMobile = incoming.phones.find((p) => p.type === 'mobile')?.number;
  const mobilePhone = pickScalar('mobilePhone', 'Mobil', existing.mobilePhone, incomingMobile);

  // Geschäftliche & private Nummern kombinieren
  const mergePhoneList = (
    field: string,
    label: string,
    existingList: string[] = [],
    incomingList: string[] = [],
  ) => {
    const seen = new Set(existingList.map((p) => phoneComparisonKey(p)).filter(Boolean));
    const merged = [...existingList];
    for (const num of incomingList) {
      const k = phoneComparisonKey(num);
      if (k && !seen.has(k) && merged.length < 2) {
        seen.add(k);
        merged.push(num);
      }
    }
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

  const businessPhones = mergePhoneList(
    'businessPhones',
    'Telefon (Geschäft)',
    existing.businessPhones ?? [],
    incoming.phones.filter((p) => p.type === 'business' || p.type === 'other').map((p) => p.number),
  );
  const homePhones = mergePhoneList(
    'homePhones',
    'Telefon (Privat)',
    existing.homePhones ?? [],
    incoming.phones.filter((p) => p.type === 'home').map((p) => p.number),
  );

  // Adresse (nur ergänzen oder fehlende Teilfelder füllen)
  const incBizAddr = incoming.addresses.find((a) => a.type === 'business') ?? incoming.addresses[0];
  const mergedBizAddr: GraphAddress | undefined = existing.businessAddress || incBizAddr
    ? {
        street: existing.businessAddress?.street || incBizAddr?.street || '',
        postalCode: existing.businessAddress?.postalCode || incBizAddr?.postalCode || '',
        city: existing.businessAddress?.city || incBizAddr?.city || '',
        state: existing.businessAddress?.state || incBizAddr?.state || '',
        countryOrRegion: existing.businessAddress?.countryOrRegion || incBizAddr?.country || '',
      }
    : undefined;

  const beforeAddrStr = formatAddrSummary(existing.businessAddress);
  const afterAddrStr = formatAddrSummary(mergedBizAddr);
  if (afterAddrStr && afterAddrStr !== beforeAddrStr) {
    diffs.push({
      field: 'businessAddress',
      label: 'Geschäftsadresse',
      before: beforeAddrStr || '—',
      after: afterAddrStr,
      action: beforeAddrStr ? 'update' : 'add',
    });
  }

  // Geburtstag
  const existingBday = existing.birthday ? existing.birthday.slice(0, 10) : undefined;
  const mergedBday = pickScalar('birthday', 'Geburtstag', existingBday, incoming.birthday);

  // Notizen sinnvoll zusammenführen statt löschen
  let personalNotes = existing.personalNotes?.trim() || undefined;
  const incNote = incoming.notes?.trim();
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

  // Kategorien vereinen
  const categories = Array.from(
    new Set([
      ...(existing.categories ?? []),
      ...incoming.categories,
      ...extraCategories,
    ].map((c) => c.trim()).filter(Boolean)),
  );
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
    companyName,
    department,
    jobTitle,
    emailAddresses: mergedEmails,
    mobilePhone,
    businessPhones,
    homePhones,
    businessAddress: internalAddrToGraph(mergedBizAddr),
    businessHomePage,
    birthday: mergedBday ? `${mergedBday}T00:00:00Z` : undefined,
    personalNotes,
    categories,
  };

  const mergedPayload = Object.fromEntries(
    Object.entries(rawPayload).filter(([, v]) => v !== undefined),
  );

  return { mergedPayload, diffs, previousPayload };
}
