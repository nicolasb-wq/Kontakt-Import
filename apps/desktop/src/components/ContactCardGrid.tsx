/**
 * @file ContactCardGrid.tsx
 * @description Kachel-Ansicht für Kontakte in Schritt 2 des Import-Assistenten (`ReviewStep.tsx`).
 * Zeigt alle Kontaktfelder kompakt als Visitenkarten-Raster an, prüft Profilbilder strikt über
 * sichere Raster-/HTTP(S)-Schemas gegen XSS und stellt Auswahl-, Bearbeitungs-, Lösch- sowie
 * Smart-Merge-Vorschau-Aktionen je Karte bereit.
 * Zusammenhänge: Wird von `ReviewStep.tsx` bei aktivem `cards`-Ansichtsmodus eingebunden, nutzt
 * Typen (`Contact`, `DuplicateAction`) aus `@kontakt-import/shared` sowie Texte aus `i18n.ts`.
 */

import {
  AlertTriangle,
  Building2,
  Cake,
  CheckCircle2,
  Copy,
  GitMerge,
  Globe,
  Mail,
  MapPin,
  Pencil,
  Phone,
  Trash2,
} from 'lucide-react';
import type { Contact, DuplicateAction } from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

/**
 * Eingabe-Props für das `ContactCardGrid`.
 * Enthält die gefilterte Kontaktliste aus `ReviewStep.tsx` sowie alle Aktions-Callbacks.
 */
interface ContactCardGridProps {
  /** Gefilterte und sortierte Kontaktliste zur Darstellung als Kacheln. */
  contacts: Contact[];
  /** Aktive UI-Sprache (`de` oder `en`). */
  language: Language;
  /** Schaltet den Import-Auswahlhaken eines einzelnen Kontakts um. */
  onToggleSelect: (id: string) => void;
  /** Öffnet den `EditDrawer` für den ausgewählten Kontakt. */
  onEdit: (contact: Contact) => void;
  /** Entfernt einen Kontakt vollständig aus der Importliste. */
  onDelete: (id: string) => void;
  /** Ändert die gewählte Duplikatbehandlung (`skip`, `update`, `create`). */
  onChangeDuplicateAction: (id: string, action: DuplicateAction) => void;
  /** Optionaler Callback zum Öffnen der Smart-Merge-Vorschau bei Outlook-Duplikaten. */
  onPreviewMerge?: (contact: Contact) => void;
}

/**
 * Liefert bis zu zwei Initialen als Fallback-Avatar, wenn kein sicheres Profilbild vorliegt.
 * @param c Kontaktdatensatz, aus dem Vor-, Nach- oder Anzeigename abgeleitet wird.
 * @returns Großgeschriebenes Kürzel aus ein bis zwei Buchstaben (oder `?`).
 */
function getInitials(c: Contact): string {
  // Ersten Buchstaben des Vornamens bzw. ersatzweise des Anzeigenamens ermitteln
  const a = c.firstName.trim()[0] || c.displayName.trim()[0] || '?';
  // Optionalen ersten Buchstaben des Nachnamens ergänzen
  const b = c.lastName.trim()[0] || '';
  return `${a}${b}`.toUpperCase();
}

/**
 * Validiert Profilbild-Quellen sicherheitskritisch gegen unsichere URI-Schemas.
 * Erlaubt ausschließlich HTTP/HTTPS-URLs oder Base64-Rastergrafiken (kein SVG oder `javascript:`).
 * @param c Kontaktdatensatz mit optionalem `photoBase64` oder `photoUrl`.
 * @returns Geprüfte Bild-URL für das `<img>`-Tag oder `undefined`.
 */
function getSafeAvatarSrc(c: Contact): string | undefined {
  const candidate = (c.photoBase64 || c.photoUrl || '').trim();
  // Leere Eingaben sofort abweisen
  if (!candidate) return undefined;
  // Reguläre Web-URLs zulassen
  if (/^https?:\/\//i.test(candidate)) return candidate;
  // Nur sichere Rasterbild-Data-URIs ohne ausführbaren Inhalt (kein SVG) zulassen
  if (/^data:image\/(?:png|jpeg|jpg|webp|gif);base64,[a-z0-9+/=\s]+$/i.test(candidate)) {
    return candidate;
  }
  return undefined;
}

/**
 * Raster-Kartenansicht für erkannte Kontakte mit Status-Badges und Schnellaktionen.
 * @param props Kontaktliste, Sprache und Interaktions-Callbacks aus `ReviewStep.tsx`.
 * @returns Responsives CSS-Grid mit Kontaktkarten.
 */
export function ContactCardGrid({
  contacts,
  language,
  onToggleSelect,
  onEdit,
  onDelete,
  onChangeDuplicateAction,
  onPreviewMerge,
}: ContactCardGridProps) {
  // Sprachabhängige Beschriftungen für Kartenstatus, Duplikat-Optionen und Aktionen laden
  const t = translations[language].review;

  return (
    <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
      {/* Durchläuft alle aktuell gefilterten Kontakte und rendert jeweils eine Kachel */}
      {contacts.map((c) => {
        // Sichere Bildquelle vorab prüfen, damit kein unsicheres Schema gerendert wird
        const avatarSrc = getSafeAvatarSrc(c);
        return (
          <div
            key={c.id}
            className={`flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-4 shadow-2xs transition-all dark:border-slate-800 dark:bg-[#1e222a] ${
              !c.selected ? 'opacity-55' : ''
            }`}
          >
            <div>
              {/* Kartenkopf */}
              <div className="flex items-start justify-between gap-2">
                <div className="flex items-center gap-3">
                  <input
                    type="checkbox"
                    checked={c.selected}
                    onChange={() => onToggleSelect(c.id)}
                    className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
                  />
                  {/* Zeigt das geprüfte Profilfoto oder weicht auf den Initialen-Avatar aus */}
                  {avatarSrc ? (
                    <img
                      src={avatarSrc}
                      alt={c.displayName}
                      className="h-11 w-11 rounded-full object-cover ring-1 ring-slate-200 dark:ring-slate-700"
                    />
                  ) : (
                    <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-full bg-[#0078d4]/15 text-sm font-semibold text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
                      {getInitials(c)}
                    </div>
                  )}
                  <div className="min-w-0">
                    <h4 className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100">
                      {c.title ? `${c.title} ` : ''}
                      {c.displayName}
                    </h4>
                    {/* Position, Beruf und Firma nur als Unterzeile einblenden, wenn mindestens eines gesetzt ist */}
                    {(c.jobTitle || c.profession || c.company) && (
                      <p className="truncate text-xs text-slate-500 dark:text-slate-400">
                        {/* Filtert leere Bestandteile heraus und verbindet Rolle, Beruf und Firma mit Mittelpunkt */}
                        {[c.jobTitle, c.profession, c.company].filter(Boolean).join(' · ')}
                      </p>
                    )}
                  </div>
                </div>

                <div className="flex items-center gap-0.5">
                  <button
                    type="button"
                    onClick={() => onEdit(c)}
                    title={t.edit}
                    className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-[#0078d4] dark:hover:bg-slate-800"
                  >
                    <Pencil className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onDelete(c.id)}
                    title={t.delete}
                    className="rounded-lg p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              {/* Kontaktfelder */}
              <div className="mt-3.5 space-y-1.5 text-xs text-slate-600 dark:text-slate-300">
                {/* Unternehmenszeile nur anzeigen, wenn ein Firmenname vorliegt */}
                {c.company && (
                  <div className="flex items-center gap-2">
                    <Building2 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">
                      {c.company}
                      {c.department ? ` (${c.department})` : ''}
                    </span>
                  </div>
                )}
                {/* Alle E-Mail-Adressen des Kontakts untereinander auflisten */}
                {c.emails.map((e, idx) => (
                  <div key={idx} className="flex items-center gap-2">
                    <Mail className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">{e.address}</span>
                  </div>
                ))}
                {/* Alle Telefonnummern inklusive Typ-Kennzeichnung (Mobil, Geschäftlich, Privat) rendern */}
                {c.phones.map((p, idx) => (
                  <div key={idx} className="flex items-center gap-2">
                    <Phone className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span>{p.number}</span>
                    <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-500 uppercase dark:bg-slate-800 dark:text-slate-400">
                      {p.type}
                    </span>
                  </div>
                ))}
                {/* Alle vorhandenen Adressen (Geschäftlich, Privat, Sonstige) mit Typ-Badge ausgeben */}
                {c.addresses.map((addr, idx) => {
                  // Lesbaren Typ-Tag für die jeweilige Adresse in der aktuellen UI-Sprache wählen
                  const typeLabel =
                    addr.type === 'home'
                      ? language === 'de'
                        ? 'Privat'
                        : 'Home'
                      : addr.type === 'business'
                        ? language === 'de'
                          ? 'Geschäftlich'
                          : 'Business'
                        : language === 'de'
                          ? 'Sonstige'
                          : 'Other';
                  return (
                    <div key={idx} className="flex items-start gap-2">
                      <MapPin className="mt-0.5 h-3.5 w-3.5 shrink-0 text-slate-400" />
                      <span className="line-clamp-2 flex-1">
                        {/* Leere Adressbestandteile vor dem Zusammensetzen mit filter(Boolean) verwerfen */}
                        {[
                          addr.street,
                          [addr.postalCode, addr.city].filter(Boolean).join(' '),
                          addr.country,
                        ]
                          .filter(Boolean)
                          .join(', ')}
                      </span>
                      <span className="shrink-0 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-500 dark:bg-slate-800 dark:text-slate-400">
                        {typeLabel}
                      </span>
                    </div>
                  );
                })}
                {/* Optionalen Geburtstag einblenden */}
                {c.birthday && (
                  <div className="flex items-center gap-2">
                    <Cake className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span>{c.birthday}</span>
                  </div>
                )}
                {/* Optionale Website-URL einblenden */}
                {c.website && (
                  <div className="flex items-center gap-2">
                    <Globe className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">{c.website}</span>
                  </div>
                )}
              </div>

              {/* Zugewiesene Kategorien als kleine Tags darstellen, sobald vorhanden */}
              {c.categories.length > 0 && (
                <div className="mt-3 flex flex-wrap gap-1">
                  {/* Durchläuft alle Kategorien des Kontakts */}
                  {c.categories.map((cat, idx) => (
                    <span
                      key={`${cat}-${idx}`}
                      className="rounded-md bg-slate-100 px-2 py-0.5 text-[10px] font-medium text-slate-600 dark:bg-slate-800 dark:text-slate-300"
                    >
                      {cat}
                    </span>
                  ))}
                </div>
              )}
            </div>

            {/* Fußbereich mit Status-Badge, Duplikat-Steuerung und Herkunftsdatei */}
            <div className="mt-4 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3 dark:border-slate-800">
              {/* Verzweigung nach Prüfstatus: Duplikat-Steuerung, Warnung oder bereit zum Import */}
              {c.duplicate ? (
                <div className="flex w-full flex-wrap items-center justify-between gap-2">
                  <span
                    className={`inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-[11px] font-medium ${
                      c.duplicate.source === 'outlook'
                        ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                        : 'bg-amber-50 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                    }`}
                  >
                    <Copy className="h-3 w-3" />
                    {c.duplicate.source === 'outlook' ? t.dupeOutlook : t.dupeFile}
                  </span>
                  <div className="flex items-center gap-1">
                    {/* Merge-Vorschau nur bei echten Outlook-Treffern anbieten */}
                    {c.duplicate.source === 'outlook' && onPreviewMerge && (
                      <button
                        type="button"
                        onClick={() => onPreviewMerge(c)}
                        className="inline-flex items-center gap-1 rounded-md border border-blue-200 px-2 py-1 text-[11px] font-medium text-blue-700 hover:bg-blue-50 dark:border-blue-900 dark:text-blue-300"
                      >
                        <GitMerge className="h-3 w-3" />
                        {t.mergePreviewBtn}
                      </button>
                    )}
                    <select
                      value={c.duplicateAction}
                      onChange={(e) =>
                        onChangeDuplicateAction(c.id, e.target.value as DuplicateAction)
                      }
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                    >
                      <option value="skip">{t.actionSkip}</option>
                      {/* Bestehenden Kontakt aktualisieren steht nur bei Outlook-Duplikaten zur Verfügung */}
                      {c.duplicate.source === 'outlook' && (
                        <option value="update">{t.actionUpdate}</option>
                      )}
                      <option value="create">{t.actionCreate}</option>
                    </select>
                  </div>
                </div>
              ) : c.warnings.length > 0 ? (
                <span className="inline-flex items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                  <AlertTriangle className="h-3 w-3" />
                  {t.statusWarning}
                </span>
              ) : (
                <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                  <CheckCircle2 className="h-3 w-3" />
                  {t.statusReady}
                </span>
              )}
              <span className="text-[10px] text-slate-400">{c.sourceFile}</span>
            </div>
          </div>
        );
      })}
    </div>
  );
}
