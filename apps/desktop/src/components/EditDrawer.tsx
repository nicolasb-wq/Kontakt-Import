/**
 * @file EditDrawer.tsx
 * @description Seitliches Bearbeitungs-Panel (Slide-Over-Drawer) zum detaillierten Korrigieren
 * einzelner Kontakte in Schritt 2 (`ReviewStep.tsx`), inklusive Name, Organisation, E-Mails,
 * Telefonnummern, vollständiger Adressen (inkl. Bundesland), Geburtstag, Bild-URL und Kategorien.
 * Wichtigkeit: Arbeitet auf einer tiefen Arbeitskopie (`structuredClone`), sodass Abbrüche keine
 * ungespeicherten Mutationen hinterlassen, und führt beim Speichern Normalisierung, Deduplizierung
 * sowie erneute Kontaktvalidierung durch.
 * Zusammenhänge: Wird von `ReviewStep.tsx` geöffnet, meldet Änderungen an `App.tsx` zurück,
 * nutzt Übersetzungen aus `i18n.ts` und Validierungs-/Normalisierungshelfer aus `@kontakt-import/shared`.
 */

import { useState } from 'react';
import { Plus, Trash2, X } from 'lucide-react';
import {
  computeDisplayName,
  normalizeBirthday,
  normalizePhone,
  validateContact,
  type AddressType,
  type Contact,
  type PhoneType,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

/**
 * Eingabe-Props für den `EditDrawer`.
 * Übergibt den ausgewählten Kontakt sowie Callbacks zum Schließen oder Übernehmen.
 */
interface EditDrawerProps {
  /** Zu bearbeitender Kontakt (wird intern geklont, um das Original nicht direkt zu mutieren). */
  contact: Contact;
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Callback zum Verwerfen der Änderungen und Schließen des Drawers. */
  onClose: () => void;
  /** Callback zum Zurückschreiben des bereinigten und neu validierten Kontakts. */
  onSave: (updated: Contact) => void;
}

/**
 * Seitlicher Editor zum manuellen Bearbeiten und Normalisieren aller Felder eines Kontakts.
 * @param props Ursprungskontakt, UI-Sprache sowie `onClose`- und `onSave`-Handler.
 * @returns Vollhoher Slide-Over-Formulardialog über das rechte Fensterende.
 */
export function EditDrawer({ contact, language, onClose, onSave }: EditDrawerProps) {
  // Lokalisierte Formularbeschriftungen für alle Kontaktabschnitte laden
  const t = translations[language].drawer;
  // Unabhängige tiefe Kopie anlegen, damit Änderungen erst beim Speichern wirksam werden
  const [draft, setDraft] = useState<Contact>(() => structuredClone(contact));
  // Kommagetrennte Textdarstellung der Kategorien für bequeme Einzelzeileneingabe
  const [categoriesText, setCategoriesText] = useState(contact.categories.join(', '));

  /**
   * Bereinigt, normalisiert und dedupliziert alle Formulareingaben vor dem Übernehmen in die Kontaktliste.
   * Aktualisiert zudem `displayName` und berechnet die Warnungen via `validateContact` neu.
   * @param e Submit-Ereignis des Kontaktformulars.
   */
  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();

    // E-Mails trimmen und case-insensitiv deduplizieren
    const seenEmails = new Set<string>();
    // Jede E-Mail-Adresse von Leerzeichen befreien
    const cleanedEmails = draft.emails
      .map((em) => ({ ...em, address: em.address.trim() }))
      // Leere Adressen sowie bereits gesehene E-Mail-Duplikate herausfiltern
      .filter((em) => {
        // Leere Eingabezeilen verwerfen
        if (!em.address) return false;
        const key = em.address.toLowerCase();
        // Doppelte Adresse unabhängig von Groß-/Kleinschreibung überspringen
        if (seenEmails.has(key)) return false;
        seenEmails.add(key);
        return true;
      });

    // Telefonnummern bereinigen, normalisieren und doppelt vorhandene Einträge entfernen
    const seenPhones = new Set<string>();
    // Jede Telefonnummer über den Shared-Normalisierer vereinheitlichen
    const cleanedPhones = draft.phones
      .map((ph) => ({ ...ph, number: normalizePhone(ph.number.trim()) }))
      // Leere oder nach Normalisierung identische Nummern herausfiltern
      .filter((ph) => {
        // Leere Nummernzeilen verwerfen
        if (!ph.number) return false;
        // Identische normalisierte Rufnummern deduplizieren
        if (seenPhones.has(ph.number)) return false;
        seenPhones.add(ph.number);
        return true;
      });

    // Adressfelder trimmen (inklusive Bundesland `state`) und komplett leere Blöcke verwerfen
    const cleanedAddresses = draft.addresses
      // Einzelne Felder jeder Adresse trimmen und leere Strings zu `undefined` normalisieren
      .map((a) => ({
        ...a,
        street: a.street?.trim() || undefined,
        postalCode: a.postalCode?.trim() || undefined,
        city: a.city?.trim() || undefined,
        state: a.state?.trim() || undefined,
        country: a.country?.trim() || undefined,
      }))
      // Nur Adressblöcke behalten, in denen mindestens ein Feld gefüllt ist
      .filter((a) => a.street || a.postalCode || a.city || a.state || a.country);

    // Kategorien anhand Komma trennen, trimmen und case-insensitiv deduplizieren
    const seenCats = new Set<string>();
    const categories = categoriesText
      .split(',')
      // Leerzeichen um jedes Kategorie-Tag entfernen
      .map((c) => c.trim())
      // Leere Einträge und doppelte Kategorien herausfiltern
      .filter((c) => {
        // Leere Segmente ignorieren
        if (!c) return false;
        const key = c.toLowerCase();
        // Doppelte Kategorie unabhängig von Groß-/Kleinschreibung überspringen
        if (seenCats.has(key)) return false;
        seenCats.add(key);
        return true;
      });

    const trimmedFirst = draft.firstName.trim();
    const trimmedLast = draft.lastName.trim();
    const trimmedCompany = draft.company?.trim() || undefined;
    const rawBirthday = draft.birthday?.trim() || '';
    // Geburtsdatum in ISO-Format überführen, bei unparsebarem Wert Rohtext als Fallback behalten
    const cleanedBirthday = rawBirthday ? normalizeBirthday(rawBirthday) || rawBirthday : undefined;

    // Bereinigten Ziel-Datensatz inklusive neu berechnetem Anzeigenamen zusammensetzen
    const updated: Contact = {
      ...draft,
      title: draft.title?.trim() || undefined,
      firstName: trimmedFirst,
      middleName: draft.middleName?.trim() || undefined,
      lastName: trimmedLast,
      nickName: draft.nickName?.trim() || undefined,
      company: trimmedCompany,
      department: draft.department?.trim() || undefined,
      jobTitle: draft.jobTitle?.trim() || undefined,
      profession: draft.profession?.trim() || undefined,
      officeLocation: draft.officeLocation?.trim() || undefined,
      spouseName: draft.spouseName?.trim() || undefined,
      website: draft.website?.trim() || undefined,
      photoUrl: draft.photoUrl?.trim() || undefined,
      notes: draft.notes?.trim() || undefined,
      birthday: cleanedBirthday,
      emails: cleanedEmails,
      phones: cleanedPhones,
      addresses: cleanedAddresses,
      categories,
      displayName: computeDisplayName(
        trimmedFirst,
        trimmedLast,
        trimmedCompany,
        cleanedEmails[0]?.address,
      ),
    };
    // Warnhinweise (z. B. fehlende Erreichbarkeit) direkt nach der Bearbeitung neu auswerten
    updated.warnings = validateContact(updated);
    onSave(updated);
  };

  // Gemeinsame Tailwind-Klassen für Eingabefelder und Labels innerhalb des Formulars
  const inputClass =
    'w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100 dark:focus:border-[#4cc2ff]';
  const labelClass = 'mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400';

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-black/40 backdrop-blur-[2px]">
      <form
        onSubmit={handleSave}
        className="flex h-full w-full max-w-xl flex-col bg-white shadow-2xl dark:bg-[#1e222a]"
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">{t.title}</h3>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-6 overflow-y-auto px-6 py-5">
          {/* Namensfelder */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionName}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className={labelClass}>{t.titleField}</label>
                <input
                  className={inputClass}
                  value={draft.title ?? ''}
                  onChange={(e) => setDraft({ ...draft, title: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.firstName}</label>
                <input
                  className={inputClass}
                  value={draft.firstName}
                  onChange={(e) => setDraft({ ...draft, firstName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.middleName}</label>
                <input
                  className={inputClass}
                  value={draft.middleName ?? ''}
                  onChange={(e) => setDraft({ ...draft, middleName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.lastName}</label>
                <input
                  className={inputClass}
                  value={draft.lastName}
                  onChange={(e) => setDraft({ ...draft, lastName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.nickName}</label>
                <input
                  className={inputClass}
                  value={draft.nickName ?? ''}
                  onChange={(e) => setDraft({ ...draft, nickName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.spouseName}</label>
                <input
                  className={inputClass}
                  value={draft.spouseName ?? ''}
                  onChange={(e) => setDraft({ ...draft, spouseName: e.target.value })}
                />
              </div>
            </div>
          </section>

          {/* Organisationsdaten */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionOrg}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div className="col-span-2">
                <label className={labelClass}>{t.company}</label>
                <input
                  className={inputClass}
                  value={draft.company ?? ''}
                  onChange={(e) => setDraft({ ...draft, company: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.jobTitle}</label>
                <input
                  className={inputClass}
                  value={draft.jobTitle ?? ''}
                  onChange={(e) => setDraft({ ...draft, jobTitle: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.profession}</label>
                <input
                  className={inputClass}
                  value={draft.profession ?? ''}
                  onChange={(e) => setDraft({ ...draft, profession: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.department}</label>
                <input
                  className={inputClass}
                  value={draft.department ?? ''}
                  onChange={(e) => setDraft({ ...draft, department: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.officeLocation}</label>
                <input
                  className={inputClass}
                  value={draft.officeLocation ?? ''}
                  onChange={(e) => setDraft({ ...draft, officeLocation: e.target.value })}
                />
              </div>
            </div>
          </section>

          {/* E-Mail-Adressen & Telefonnummern */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionComm}
            </h4>

            <div className="space-y-2">
              <label className={labelClass}>{t.emails}</label>
              {/* Durchläuft alle bearbeitbaren E-Mail-Zeilen des Kontakts */}
              {draft.emails.map((em, idx) => (
                <div key={idx} className="flex gap-2">
                  <input
                    type="email"
                    className={inputClass}
                    value={em.address}
                    onChange={(e) => {
                      // Kopiert das E-Mail-Array immutabel und aktualisiert den bearbeiteten Eintrag
                      const next = [...draft.emails];
                      next[idx] = { ...em, address: e.target.value };
                      setDraft({ ...draft, emails: next });
                    }}
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        // Entfernt gezielt die E-Mail am aktuellen Index
                        emails: draft.emails.filter((_, i) => i !== idx),
                      })
                    }
                    className="rounded-lg border border-slate-200 p-2 text-slate-500 hover:text-red-600 dark:border-slate-700"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={() =>
                  setDraft({ ...draft, emails: [...draft.emails, { address: '' }] })
                }
                className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
              >
                <Plus className="h-3.5 w-3.5" /> {t.addEmail}
              </button>
            </div>

            <div className="space-y-2 pt-2">
              <label className={labelClass}>{t.phones}</label>
              {/* Durchläuft alle Telefonnummern mit Typauswahl (Mobil, Geschäftlich, Privat, Sonstige) */}
              {draft.phones.map((ph, idx) => (
                <div key={idx} className="flex gap-2">
                  <select
                    className="w-36 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    value={ph.type}
                    onChange={(e) => {
                      // Aktualisiert den Telefontyp am jeweiligen Index ohne direkte Mutation
                      const next = [...draft.phones];
                      next[idx] = { ...ph, type: e.target.value as PhoneType };
                      setDraft({ ...draft, phones: next });
                    }}
                  >
                    <option value="mobile">{t.phoneMobile}</option>
                    <option value="business">{t.phoneBusiness}</option>
                    <option value="home">{t.phoneHome}</option>
                    <option value="other">{t.phoneOther}</option>
                  </select>
                  <input
                    className={inputClass}
                    value={ph.number}
                    onChange={(e) => {
                      // Aktualisiert die Rufnummer am jeweiligen Index
                      const next = [...draft.phones];
                      next[idx] = { ...ph, number: e.target.value };
                      setDraft({ ...draft, phones: next });
                    }}
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        // Entfernt die Telefonnummer am jeweiligen Index aus dem Entwurf
                        phones: draft.phones.filter((_, i) => i !== idx),
                      })
                    }
                    className="rounded-lg border border-slate-200 p-2 text-slate-500 hover:text-red-600 dark:border-slate-700"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={() =>
                  setDraft({
                    ...draft,
                    phones: [...draft.phones, { number: '', type: 'mobile' }],
                  })
                }
                className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
              >
                <Plus className="h-3.5 w-3.5" /> {t.addPhone}
              </button>
            </div>
          </section>

          {/* Postanschriften */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionAddress}
            </h4>
            {/* Durchläuft alle hinterlegten Adressblöcke (Geschäftlich, Privat, Sonstige) */}
            {draft.addresses.map((addr, idx) => (
              <div
                key={idx}
                className="space-y-2 rounded-xl border border-slate-200 p-3 dark:border-slate-700"
              >
                <div className="flex items-center justify-between">
                  <select
                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    value={addr.type}
                    onChange={(e) => {
                      // Ändert den Adresstyp am aktuellen Index
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, type: e.target.value as AddressType };
                      setDraft({ ...draft, addresses: next });
                    }}
                  >
                    <option value="business">{t.phoneBusiness}</option>
                    <option value="home">{t.phoneHome}</option>
                    <option value="other">{t.phoneOther}</option>
                  </select>
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        // Entfernt diesen kompletten Adressblock über den Listenindex
                        addresses: draft.addresses.filter((_, i) => i !== idx),
                      })
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
                <input
                  placeholder={t.street}
                  className={inputClass}
                  value={addr.street ?? ''}
                  onChange={(e) => {
                    // Aktualisiert Straße und Hausnummer im Adressblock
                    const next = [...draft.addresses];
                    next[idx] = { ...addr, street: e.target.value };
                    setDraft({ ...draft, addresses: next });
                  }}
                />
                <div className="grid grid-cols-3 gap-2">
                  <input
                    placeholder={t.postalCode}
                    className={inputClass}
                    value={addr.postalCode ?? ''}
                    onChange={(e) => {
                      // Aktualisiert die Postleitzahl im Adressblock
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, postalCode: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                  <input
                    placeholder={t.city}
                    className={`col-span-2 ${inputClass}`}
                    value={addr.city ?? ''}
                    onChange={(e) => {
                      // Aktualisiert den Ortsnamen im Adressblock
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, city: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    placeholder={t.state}
                    className={inputClass}
                    value={addr.state ?? ''}
                    onChange={(e) => {
                      // Aktualisiert Bundesland/Region im Adressblock
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, state: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                  <input
                    placeholder={t.country}
                    className={inputClass}
                    value={addr.country ?? ''}
                    onChange={(e) => {
                      // Aktualisiert das Land im Adressblock
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, country: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                </div>
              </div>
            ))}
            <button
              type="button"
              onClick={() =>
                setDraft({
                  ...draft,
                  addresses: [...draft.addresses, { type: 'business' }],
                })
              }
              className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
            >
              <Plus className="h-3.5 w-3.5" /> {t.addAddress}
            </button>
          </section>

          {/* Erweiterte Outlook-Felder */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionExtra}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className={labelClass}>{t.birthday}</label>
                <input
                  type="date"
                  className={inputClass}
                  value={draft.birthday ?? ''}
                  onChange={(e) => setDraft({ ...draft, birthday: e.target.value || undefined })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.website}</label>
                <input
                  className={inputClass}
                  value={draft.website ?? ''}
                  onChange={(e) => setDraft({ ...draft, website: e.target.value })}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.photoUrl}</label>
                <input
                  className={inputClass}
                  placeholder="https://..."
                  value={draft.photoUrl ?? ''}
                  onChange={(e) => setDraft({ ...draft, photoUrl: e.target.value || undefined })}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.categories}</label>
                <input
                  className={inputClass}
                  value={categoriesText}
                  onChange={(e) => setCategoriesText(e.target.value)}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.notes}</label>
                <textarea
                  rows={3}
                  className={inputClass}
                  value={draft.notes ?? ''}
                  onChange={(e) => setDraft({ ...draft, notes: e.target.value })}
                />
              </div>
            </div>
          </section>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200 px-6 py-4 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
          >
            {t.cancel}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-[#0078d4] px-4 py-2 text-sm font-semibold text-white hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
          >
            {t.save}
          </button>
        </div>
      </form>
    </div>
  );
}
