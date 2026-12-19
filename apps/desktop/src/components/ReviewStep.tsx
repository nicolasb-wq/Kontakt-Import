/**
 * @file ReviewStep.tsx
 * @description Schritt 2 des 3-Schritt-Assistenten: Prüf-, Bereinigungs- und Kontrollansicht aller
 * eingelesenen Kontakte vor dem endgültigen Speichern. Bietet drei Darstellungsmodi (flache Tabelle,
 * nach Firmen gruppierte Ansicht, Kachelraster über `ContactCardGrid.tsx`), Live-Suche, Sortierung,
 * Bulk-Bereinigungsaktionen (Datei-Duplikate überspringen, Outlook-Treffer mergen, Junk abwählen,
 * Sammelkategorien und Landesvorwahl nachrüsten), einen Detail-Editor (`EditDrawer.tsx`) sowie die
 * Smart-Merge-Vorschau (`MergePreviewModal.tsx`).
 * Wichtigkeit: Verhindert fehlerhafte oder doppelte Kontakte im produktiven Outlook-Adressbuch durch
 * klare visuelle Warn-, Duplikat- und Vorschau-Werkzeuge.
 * Zusammenhänge: Wird von `App.tsx` gesteuert, bindet `ContactCardGrid.tsx`, `EditDrawer.tsx` und
 * `MergePreviewModal.tsx` ein, nutzt `groupContactsByCompany`/`isJunkContact` aus `@kontakt-import/shared`
 * sowie Übersetzungen aus `i18n.ts`.
 */

import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Building2,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Copy,
  GitMerge,
  LayoutGrid,
  List,
  Mail,
  Pencil,
  Phone,
  Plus,
  RefreshCw,
  Search,
  Sparkles,
  Tag,
  Trash2,
} from 'lucide-react';
import {
  groupContactsByCompany,
  isJunkContact,
  type Contact,
  type DuplicateAction,
  type OutlookExistingContact,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import { ContactCardGrid } from './ContactCardGrid';
import { EditDrawer } from './EditDrawer';
import { MergePreviewModal } from './MergePreviewModal';

/** Darstellungsmodus der Kontaktliste in Schritt 2 (`table`, `company` oder `cards`). */
type ViewMode = 'table' | 'company' | 'cards';
/** Aktives Sortierkriterium für die gefilterte Kontaktliste. */
type SortMode = 'default' | 'nameAsc' | 'companyAsc' | 'statusFirst';

/**
 * Eingabe-Props für `ReviewStep`.
 * Stellt Kontaktliste, Outlook-Bestandsdaten und alle Bearbeitungs-/Bulk-Callbacks aus `App.tsx` bereit.
 */
interface ReviewStepProps {
  /** Alle aktuell im Importassistenten geladenen Kontakte. */
  contacts: Contact[];
  /** Vorab geladene Bestandskontakte aus Outlook bzw. Demo-Konto für den Duplikat- und Merge-Vergleich. */
  outlookContacts: OutlookExistingContact[];
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Aktiviert die vereinfachte Ansicht mit weniger Bedienelementen (Geführter Modus). */
  guidedMode?: boolean;
  /** Standard-Landesvorwahl (z. B. `+49`), die beim Nachformatieren lokaler Nummern ergänzt wird. */
  defaultCountryCode: string;
  /** Kennzeichnet einen laufenden Live-Abgleich mit den Outlook-Bestandskontakten. */
  isCheckingOutlook: boolean;
  /** Übernimmt Änderungen an einem einzelnen Kontakt aus dem `EditDrawer`. */
  onUpdateContact: (updated: Contact) => void;
  /** Entfernt einen einzelnen Kontakt anhand seiner ID aus dem Import. */
  onDeleteContact: (id: string) => void;
  /** Schaltet das Auswahl-Häkchen eines einzelnen Kontakts um. */
  onToggleSelect: (id: string) => void;
  /** Aktiviert oder deaktiviert die Auswahl aller Kontakte auf einmal. */
  onToggleSelectAll: (selected: boolean) => void;
  /** Ändert die Duplikat-Strategie (`skip`, `update`, `create`) für einen Kontakt. */
  onChangeDuplicateAction: (id: string, action: DuplicateAction) => void;
  /** Setzt alle erkannten Datei-Duplikate per Klick auf `skip`. */
  onBulkSkipFileDuplicates: () => void;
  /** Setzt alle erkannten Outlook-Duplikate per Klick auf Smart-Merge (`update`). */
  onBulkMergeOutlookDuplicates: () => void;
  /** Wählt mutmaßliche Junk-/Systemadressen (z. B. `noreply@`) automatisch ab. */
  onBulkDeselectJunk: () => void;
  /** Fügt allen aktuell ausgewählten Kontakten eine Kategorie hinzu. */
  onBulkAddCategory: (category: string) => void;
  /** Ändert die Standard-Landesvorwahl und formatiert lokale Telefonnummern neu. */
  onChangeDefaultCountryCode: (code: string) => void;
  /** Führt einen frischen Abgleich der Importkontakte gegen das verbundene Outlook-Konto durch. */
  onCheckOutlookDuplicates: () => Promise<void>;
  /** Navigiert zurück zu Schritt 1, um weitere Dateien oder Texte hinzuzufügen. */
  onAddMoreFiles: () => void;
  /** Wechselt zu Schritt 3 (Speichern / Exportieren). */
  onContinueToSave: () => void;
}

/**
 * Schritt-2-Komponente zur Prüfung, Bereinigung, Sortierung und Einzelbearbeitung importierter Kontakte.
 * @param props Kontaktbestand, Outlook-Vergleichsdaten und Steuerungs-Callbacks aus `App.tsx`.
 * @returns Vollständige Review-Oberfläche inklusive Detail-Drawer und Merge-Vorschau-Modal.
 */
export function ReviewStep({
  contacts,
  outlookContacts,
  language,
  guidedMode = true,
  defaultCountryCode,
  isCheckingOutlook,
  onUpdateContact,
  onDeleteContact,
  onToggleSelect,
  onToggleSelectAll,
  onChangeDuplicateAction,
  onBulkSkipFileDuplicates,
  onBulkMergeOutlookDuplicates,
  onBulkDeselectJunk,
  onBulkAddCategory,
  onChangeDefaultCountryCode,
  onCheckOutlookDuplicates,
  onAddMoreFiles,
  onContinueToSave,
}: ReviewStepProps) {
  // Lokalisierte Texte für die Prüfansicht laden
  const t = translations[language].review;
  // Suchtext zur Echtzeitfilterung über Name, Firma, E-Mail, Telefon, Quelle und Kategorien
  const [search, setSearch] = useState('');
  // Aktiver Anzeigemodus (Tabelle, Firmengruppen oder Kacheln)
  const [viewMode, setViewMode] = useState<ViewMode>('table');
  // Aktuelle Sortierreihenfolge der Kontaktliste
  const [sortMode, setSortMode] = useState<SortMode>('default');
  // Eingabewert für die Sammelkategorie-Zuweisung
  const [bulkCat, setBulkCat] = useState('');
  // Klappt Profi-Werkzeuge (Vorwahl, Sammelkategorien, Sortierung) im Geführten Modus bei Bedarf auf
  const [showAdvancedTools, setShowAdvancedTools] = useState(false);
  // Aktuell im `EditDrawer` geöffneter Kontakt oder `null`
  const [editing, setEditing] = useState<Contact | null>(null);
  // Paar aus Import- und Outlook-Kontakt für das `MergePreviewModal` oder `null`
  const [mergeTarget, setMergeTarget] = useState<{
    incoming: Contact;
    existing: OutlookExistingContact;
  } | null>(null);

  // Indiziert vorhandene Outlook-Kontakte per ID für O(1)-Zugriff bei Duplikat-Buttons und Merge-Vorschau
  const outlookById = useMemo(
    // Ordnet jedem Outlook-Bestandskontakt seine eindeutige ID als Map-Eintrag zu
    () => new Map(outlookContacts.map((oc) => [oc.id, oc])),
    [outlookContacts],
  );

  // Aggregiert Kennzahlen für die Statistik-Karten und Bulk-Aktionen in einem Durchlauf
  const stats = useMemo(() => {
    let selected = 0;
    let warnings = 0;
    let fileDupes = 0;
    let outlookDupes = 0;
    let junkCount = 0;
    // Zählt Auswahlstatus, Warnungen, Duplikatquellen und erkannten Junk über alle Kontakte
    for (const c of contacts) {
      // Ausgewählte Kontakte mitzählen
      if (c.selected) selected++;
      // Kontakte mit Validierungswarnungen erfassen
      if (c.warnings.length > 0) warnings++;
      // Duplikate innerhalb der importierten Dateien zählen
      if (c.duplicate?.source === 'file') fileDupes++;
      // Duplikate gegen bereits vorhandene Outlook-Kontakte zählen
      if (c.duplicate?.source === 'outlook') outlookDupes++;
      // Noch ausgewählte Junk-/Sammelkontakte für den Bereinigungs-Button zählen
      if (c.selected && isJunkContact(c)) junkCount++;
    }
    return { total: contacts.length, selected, warnings, fileDupes, outlookDupes, junkCount };
  }, [contacts]);

  // Filtert nach Suchbegriff und sortiert eine flache Arbeitskopie gemäß gewähltem SortMode
  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    // Suchfilter anwenden oder flache Kopie aller Kontakte anlegen, damit .sort() nicht den State mutiert
    const list = q
      ? contacts.filter((c) => {
          // Alle durchsuchbaren Textfelder inklusive Beruf, Spitzname, Büro, E-Mails, Telefonnummern und Kategorien bündeln
          const hay = [
            c.displayName,
            c.nickName,
            c.company,
            c.jobTitle,
            c.profession,
            c.officeLocation,
            c.spouseName,
            c.sourceFile,
            // E-Mail-Adressen für die Volltextsuche extrahieren
            ...c.emails.map((e) => e.address),
            // Telefonnummern für die Volltextsuche extrahieren
            ...c.phones.map((p) => p.number),
            ...c.categories,
          ]
            // Leere Felder vor dem Zusammenfügen herausfiltern
            .filter(Boolean)
            .join(' ')
            .toLowerCase();
          return hay.includes(q);
        })
      : [...contacts];

    // Gewünschte Sortierung auf die gefilterte Liste anwenden
    if (sortMode === 'nameAsc') {
      list.sort((a, b) =>
        (a.lastName || a.displayName).localeCompare(b.lastName || b.displayName, 'de'),
      );
    } else if (sortMode === 'companyAsc') {
      // Kontakte ohne Firma mit 'zzz' ans Ende der alphabetischen Liste sortieren
      list.sort((a, b) => (a.company || 'zzz').localeCompare(b.company || 'zzz', 'de'));
    } else if (sortMode === 'statusFirst') {
      /** Bewertet einen Kontakt nach Prüfpriorität: Duplikate (0) vor Warnungen (1) vor fehlerfrei (2). */
      const score = (c: Contact) => (c.duplicate ? 0 : c.warnings.length > 0 ? 1 : 2);
      list.sort((a, b) => score(a) - score(b));
    }

    return list;
  }, [contacts, search, sortMode]);

  // Gruppiert Kontakte nur dann nach Unternehmen, wenn die Firmenansicht tatsächlich aktiv ist
  const groups = useMemo(
    () => (viewMode === 'company' ? groupContactsByCompany(filtered, t.noCompany) : []),
    [filtered, viewMode, t.noCompany],
  );

  // Kennzeichnet, ob der „Alle auswählen“-Kopfhaken aktiv dargestellt werden soll
  const allSelected = contacts.length > 0 && stats.selected === contacts.length;

  /**
   * Öffnet das Smart-Merge-Vorschaufenster für einen Kontakt, sofern ein zugehöriges
   * Outlook-Duplikat im geladenen Bestand (`outlookById`) existiert.
   * @param c Importierter Kontakt mit erkanntem Outlook-Duplikat.
   */
  const openMergePreview = (c: Contact) => {
    // Nur bei echten Outlook-Duplikaten existiert ein Vergleichskontakt in Outlook
    if (!c.duplicate || c.duplicate.source !== 'outlook') return;
    const existing = outlookById.get(c.duplicate.matchedId);
    // Vorschau nur öffnen, wenn der gematchte Datensatz geladen ist
    if (existing) {
      setMergeTarget({ incoming: c, existing });
    }
  };

  /**
   * Rendert eine einzelne Kontaktzeile sowohl für die flache Tabelle als auch innerhalb der Firmengruppen.
   * @param c Darzustellender Kontakt.
   * @returns JSX-Tabellenzeile `<tr>` mit Auswahl-, Kontakt-, Status- und Aktionsspalten.
   */
  const renderRow = (c: Contact) => (
    <tr
      key={c.id}
      className={`border-t border-slate-100 transition-colors hover:bg-slate-50/80 dark:border-slate-800 dark:hover:bg-slate-800/40 ${
        !c.selected ? 'opacity-50' : ''
      }`}
    >
      <td className="px-4 py-3 align-top">
        <input
          type="checkbox"
          checked={c.selected}
          onChange={() => onToggleSelect(c.id)}
          className="mt-1 h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
        />
      </td>

      <td className="px-4 py-3 align-top">
        <div className="font-medium text-slate-900 dark:text-slate-100">
          {c.title ? `${c.title} ` : ''}
          {c.displayName}
        </div>
        {/* Optionale Position, Beruf/Beschäftigung und Abteilung als Unterzeile einblenden */}
        {(c.jobTitle || c.profession || c.department) && (
          <div className="text-xs text-slate-500 dark:text-slate-400">
            {[c.jobTitle, c.profession, c.department].filter(Boolean).join(' · ')}
          </div>
        )}
        <div className="mt-0.5 text-[11px] text-slate-400">{c.sourceFile}</div>
      </td>

      <td className="px-4 py-3 align-top text-sm text-slate-700 dark:text-slate-300">
        {c.company || <span className="text-slate-400">—</span>}
        {/* PLZ und Ort der ersten Adresse als Zusatzinfo unter dem Firmennamen anzeigen */}
        {c.addresses[0]?.city && (
          <div className="text-xs text-slate-400">
            {/* Leere Adressbestandteile herausfiltern und PLZ/Ort mit Leerzeichen verbinden */}
            {[c.addresses[0].postalCode, c.addresses[0].city].filter(Boolean).join(' ')}
          </div>
        )}
      </td>

      <td className="px-4 py-3 align-top text-xs">
        <div className="space-y-1">
          {/* Alle E-Mail-Adressen des Kontakts untereinander rendern */}
          {c.emails.map((e, i) => (
            <div key={i} className="flex items-center gap-1.5 text-slate-700 dark:text-slate-300">
              <Mail className="h-3 w-3 shrink-0 text-slate-400" />
              <span className="truncate">{e.address}</span>
            </div>
          ))}
          {/* Alle Telefonnummern des Kontakts untereinander rendern */}
          {c.phones.map((p, i) => (
            <div key={i} className="flex items-center gap-1.5 text-slate-600 dark:text-slate-400">
              <Phone className="h-3 w-3 shrink-0 text-slate-400" />
              <span>{p.number}</span>
            </div>
          ))}
        </div>
      </td>

      <td className="px-4 py-3 align-top">
        <div className="flex flex-col gap-1.5">
          {/* Statusspalte verzweigt in Duplikat-Steuerung, Warnhinweis oder Bereit-Badge */}
          {c.duplicate ? (
            <>
              <span
                className={`inline-flex w-fit items-center gap-1 rounded-full px-2 py-0.5 text-[11px] font-medium ${
                  c.duplicate.source === 'outlook'
                    ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                    : 'bg-amber-50 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                }`}
              >
                <Copy className="h-3 w-3" />
                {c.duplicate.source === 'outlook' ? t.dupeOutlook : t.dupeFile}
              </span>
              <div className="flex flex-wrap items-center gap-1.5">
                <select
                  value={c.duplicateAction}
                  onChange={(e) => onChangeDuplicateAction(c.id, e.target.value as DuplicateAction)}
                  className="w-fit rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  <option value="skip">{t.actionSkip}</option>
                  {/* Aktualisieren steht nur zur Verfügung, wenn der Treffer aus Outlook stammt */}
                  {c.duplicate.source === 'outlook' && (
                    <option value="update">{t.actionUpdate}</option>
                  )}
                  <option value="create">{t.actionCreate}</option>
                </select>
                {/* Vorschau-Button nur anzeigen, wenn ein Outlook-Duplikat samt Vergleichsdaten vorliegt */}
                {c.duplicate.source === 'outlook' && outlookById.has(c.duplicate.matchedId) && (
                  <button
                    type="button"
                    onClick={() => openMergePreview(c)}
                    className="inline-flex items-center gap-1 rounded-md border border-blue-200 px-2 py-1 text-[11px] font-medium text-blue-700 hover:bg-blue-50 dark:border-blue-900 dark:text-blue-300"
                  >
                    <GitMerge className="h-3 w-3" />
                    {t.mergePreviewBtn}
                  </button>
                )}
              </div>
            </>
          ) : c.warnings.length > 0 ? (
            <span className="inline-flex w-fit items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
              <AlertTriangle className="h-3 w-3" />
              {t.statusWarning}
            </span>
          ) : (
            <span className="inline-flex w-fit items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
              <CheckCircle2 className="h-3 w-3" />
              {t.statusReady}
            </span>
          )}
        </div>
      </td>

      <td className="px-4 py-3 align-top text-right">
        <div className="inline-flex items-center gap-1">
          <button
            type="button"
            onClick={() => setEditing(c)}
            title={t.edit}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 hover:text-[#0078d4] dark:hover:bg-slate-800 dark:hover:text-[#4cc2ff]"
          >
            <Pencil className="h-4 w-4" />
          </button>
          <button
            type="button"
            onClick={() => onDeleteContact(c.id)}
            title={t.delete}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50"
          >
            <Trash2 className="h-4 w-4" />
          </button>
        </div>
      </td>
    </tr>
  );

  return (
    <div className="mx-auto max-w-6xl space-y-5">
      {/* Kopfzeile mit Titel und Navigations-/Abgleichsschaltflächen */}
      <div className="flex flex-wrap items-center justify-between gap-4">
        <h2 className={`font-semibold tracking-tight text-slate-900 dark:text-slate-100 ${guidedMode ? 'text-xl' : 'text-2xl'}`}>
          {t.title}
        </h2>
        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={onAddMoreFiles}
            className={`inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 ${
              guidedMode ? 'px-4 py-2.5 text-sm' : 'px-3.5 py-2 text-xs'
            }`}
          >
            <Plus className="h-4 w-4" />
            {t.addMoreFiles}
          </button>
          {!guidedMode && (
            <button
              type="button"
              onClick={onCheckOutlookDuplicates}
              disabled={isCheckingOutlook}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#0078d4]/30 bg-[#0078d4]/10 px-3.5 py-2 text-xs font-medium text-[#0078d4] hover:bg-[#0078d4]/15 dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10 dark:text-[#4cc2ff]"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${isCheckingOutlook ? 'animate-spin' : ''}`} />
              {isCheckingOutlook ? t.checkingOutlook : t.checkOutlookDupes}
            </button>
          )}
          <button
            type="button"
            disabled={stats.selected === 0}
            onClick={onContinueToSave}
            className={`inline-flex items-center gap-2 rounded-xl bg-[#0078d4] font-bold text-white shadow-md hover:bg-[#106ebe] disabled:opacity-40 dark:bg-[#4cc2ff] dark:text-slate-950 ${
              guidedMode ? 'min-h-[48px] px-6 py-3 text-base' : 'px-4 py-2 text-xs'
            }`}
          >
            {t.nextSave} ({stats.selected})
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Statistik-Karten (im Profi-Modus alle 5, im Geführten Modus kompakt auf die wichtigsten fokussiert) */}
      <div className={`grid grid-cols-2 gap-3 ${guidedMode ? 'sm:grid-cols-3' : 'sm:grid-cols-5'}`}>
        {/* Durchläuft die relevanten Kennzahlen für die Statusübersicht */}
        {(guidedMode
          ? [
              { label: t.statsSelected, value: stats.selected, color: 'text-[#0078d4] dark:text-[#4cc2ff]' },
              { label: t.statsOutlookDupes, value: stats.outlookDupes, color: 'text-blue-600 dark:text-blue-400' },
              { label: t.statsWarnings, value: stats.warnings, color: 'text-amber-600 dark:text-amber-400' },
            ]
          : [
              { label: t.statsTotal, value: stats.total, color: 'text-slate-900 dark:text-slate-100' },
              { label: t.statsSelected, value: stats.selected, color: 'text-[#0078d4] dark:text-[#4cc2ff]' },
              { label: t.statsWarnings, value: stats.warnings, color: 'text-amber-600 dark:text-amber-400' },
              { label: t.statsFileDupes, value: stats.fileDupes, color: 'text-amber-600 dark:text-amber-400' },
              { label: t.statsOutlookDupes, value: stats.outlookDupes, color: 'text-blue-600 dark:text-blue-400' },
            ]
        ).map((s) => (
          <div
            key={s.label}
            className="rounded-xl border border-slate-200 bg-white px-4 py-3 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
          >
            <div className="text-xs text-slate-500 dark:text-slate-400">{s.label}</div>
            <div className={`mt-1 text-xl font-semibold ${s.color}`}>{s.value}</div>
          </div>
        ))}
      </div>

      {/* Im Geführten Modus: Schnell-Bereinigung nur bei echten Duplikaten/Junk + einklappbare Profi-Werkzeuge */}
      {(!guidedMode ||
        stats.fileDupes > 0 ||
        stats.outlookDupes > 0 ||
        stats.junkCount > 0 ||
        showAdvancedTools) && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white px-4 py-3 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1 text-xs font-semibold text-slate-600 dark:text-slate-400">
              <Sparkles className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
              {t.bulkTitle}
            </span>

            {/* Schnellaktion für Datei-Duplikate nur einblenden, wenn solche erkannt wurden */}
            {stats.fileDupes > 0 && (
              <button
                type="button"
                onClick={onBulkSkipFileDuplicates}
                className="rounded-lg border border-amber-200 bg-amber-50 px-2.5 py-1 text-xs font-medium text-amber-800 hover:bg-amber-100 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-300"
              >
                {t.bulkSkipFileDupes}
              </button>
            )}

            {/* Schnellaktion für Smart-Merge nur einblenden, wenn Outlook-Duplikate vorliegen */}
            {stats.outlookDupes > 0 && (
              <button
                type="button"
                onClick={onBulkMergeOutlookDuplicates}
                className="rounded-lg border border-blue-200 bg-blue-50 px-2.5 py-1 text-xs font-medium text-blue-700 hover:bg-blue-100 dark:border-blue-900/60 dark:bg-blue-950/40 dark:text-blue-300"
              >
                {t.bulkMergeOutlookDupes}
              </button>
            )}

            {/* Junk-Abwahl-Schaltfläche nur einblenden, solange noch Junk-Kontakte markiert sind */}
            {stats.junkCount > 0 && (
              <button
                type="button"
                onClick={onBulkDeselectJunk}
                className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                {t.bulkHideJunk} ({stats.junkCount})
              </button>
            )}
          </div>

          {(!guidedMode || showAdvancedTools) && (
            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-1.5">
                <span className="text-xs text-slate-500">{t.countryCodeLabel}</span>
                <select
                  value={defaultCountryCode}
                  onChange={(e) => onChangeDefaultCountryCode(e.target.value)}
                  className="rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  <option value="">{t.countryNone}</option>
                  <option value="+49">🇩🇪 +49</option>
                  <option value="+43">🇦🇹 +43</option>
                  <option value="+41">🇨🇭 +41</option>
                  <option value="+1">🇺🇸 +1</option>
                </select>
              </div>

              <div className="flex items-center gap-1">
                <input
                  value={bulkCat}
                  onChange={(e) => setBulkCat(e.target.value)}
                  placeholder={t.bulkCategoryPlaceholder}
                  className="w-44 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                />
                <button
                  type="button"
                  disabled={!bulkCat.trim() || stats.selected === 0}
                  onClick={() => {
                    onBulkAddCategory(bulkCat.trim());
                    setBulkCat('');
                  }}
                  className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                >
                  <Tag className="h-3 w-3" />
                  {t.bulkCategoryApply}
                </button>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Suche, optionaler Werkzeuge-Schalter im Geführten Modus & 3-Modus-Ansichtsschalter */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="relative min-w-[240px] flex-1">
          <Search className="pointer-events-none absolute top-2.5 left-3 h-4 w-4 text-slate-400" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder={t.searchPlaceholder}
            className="w-full rounded-xl border border-slate-200 bg-white py-2 pr-3 pl-9 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-[#1e222a] dark:text-slate-100 dark:focus:border-[#4cc2ff]"
          />
        </div>

        {guidedMode && (
          <button
            type="button"
            onClick={() => setShowAdvancedTools((v) => !v)}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-[#1e222a] dark:text-slate-200"
          >
            <span>
              {language === 'de' ? 'Weitere Werkzeuge' : 'More tools'}
            </span>
            {showAdvancedTools ? (
              <ChevronUp className="h-3.5 w-3.5" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5" />
            )}
          </button>
        )}

        {(!guidedMode || showAdvancedTools) && (
          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-1.5 text-xs dark:border-slate-700 dark:bg-[#1e222a]">
              <span className="text-slate-500">{t.sortLabel}</span>
              <select
                value={sortMode}
                onChange={(e) => setSortMode(e.target.value as SortMode)}
                className="bg-transparent font-medium text-slate-800 focus:outline-none dark:text-slate-100"
              >
                <option value="default">{t.sortDefault}</option>
                <option value="nameAsc">{t.sortNameAsc}</option>
                <option value="companyAsc">{t.sortCompanyAsc}</option>
                <option value="statusFirst">{t.sortStatus}</option>
              </select>
            </div>

            <div className="flex items-center rounded-xl border border-slate-200 bg-white p-1 dark:border-slate-700 dark:bg-[#1e222a]">
              <button
                type="button"
                onClick={() => setViewMode('table')}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
                  viewMode === 'table'
                    ? 'bg-slate-100 text-slate-900 dark:bg-slate-700 dark:text-white'
                    : 'text-slate-500 hover:text-slate-800 dark:text-slate-400'
                }`}
              >
                <List className="h-3.5 w-3.5" />
                {t.flatList}
              </button>
              <button
                type="button"
                onClick={() => setViewMode('company')}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
                  viewMode === 'company'
                    ? 'bg-slate-100 text-slate-900 dark:bg-slate-700 dark:text-white'
                    : 'text-slate-500 hover:text-slate-800 dark:text-slate-400'
                }`}
              >
                <Building2 className="h-3.5 w-3.5" />
                {t.groupByCompany}
              </button>
              <button
                type="button"
                onClick={() => setViewMode('cards')}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
                  viewMode === 'cards'
                    ? 'bg-slate-100 text-slate-900 dark:bg-slate-700 dark:text-white'
                    : 'text-slate-500 hover:text-slate-800 dark:text-slate-400'
                }`}
              >
                <LayoutGrid className="h-3.5 w-3.5" />
                {t.cardGrid}
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Inhaltsansicht je nach Suchtreffern und ausgewähltem ViewMode */}
      {filtered.length === 0 ? (
        <div className="rounded-2xl border border-slate-200 bg-white p-12 text-center text-sm text-slate-500 dark:border-slate-800 dark:bg-[#1e222a]">
          {t.empty}
        </div>
      ) : viewMode === 'cards' ? (
        <ContactCardGrid
          contacts={filtered}
          language={language}
          onToggleSelect={onToggleSelect}
          onEdit={setEditing}
          onDelete={onDeleteContact}
          onChangeDuplicateAction={onChangeDuplicateAction}
          onPreviewMerge={openMergePreview}
        />
      ) : viewMode === 'company' ? (
        <div className="space-y-4">
          {/* Durchläuft alle gebildeten Unternehmensgruppen mit eigener Untertabelle */}
          {groups.map((group, idx) => (
            <div
              key={`${group.company}-${idx}`}
              className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
            >
              <div className="flex items-center justify-between bg-slate-50 px-4 py-2.5 dark:bg-slate-800/60">
                <div className="flex items-center gap-2 text-sm font-semibold text-slate-800 dark:text-slate-200">
                  <Building2 className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
                  <span>{group.company}</span>
                </div>
                <span className="rounded-full bg-white px-2.5 py-0.5 text-xs font-medium text-slate-600 dark:bg-slate-900 dark:text-slate-300">
                  {group.contacts.length}
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left">
                  {/* Rendert jede Kontaktzeile innerhalb der jeweiligen Unternehmensgruppe */}
                  <tbody>{group.contacts.map(renderRow)}</tbody>
                </table>
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div className="overflow-x-auto">
            <table className="w-full text-left">
              <thead className="bg-slate-50 text-xs font-semibold text-slate-500 dark:bg-slate-800/60 dark:text-slate-400">
                <tr>
                  <th className="w-10 px-4 py-3">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={() => onToggleSelectAll(!allSelected)}
                      className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
                    />
                  </th>
                  <th className="px-4 py-3">{t.colName}</th>
                  <th className="px-4 py-3">{t.colCompany}</th>
                  <th className="px-4 py-3">{t.colContact}</th>
                  <th className="px-4 py-3">{t.colStatus}</th>
                  <th className="px-4 py-3 text-right">{t.colActions}</th>
                </tr>
              </thead>
              {/* Rendert alle gefilterten Kontakte als flache Tabellenzeilen */}
              <tbody>{filtered.map(renderRow)}</tbody>
            </table>
          </div>
        </div>
      )}

      {/* Seitlichen Bearbeitungs-Drawer einblenden, sobald ein Kontakt zum Editieren gewählt wurde */}
      {editing && (
        <EditDrawer
          contact={editing}
          language={language}
          onClose={() => setEditing(null)}
          onSave={(updated) => {
            onUpdateContact(updated);
            setEditing(null);
          }}
        />
      )}

      {/* Smart-Merge-Vorschaumodal öffnen, wenn ein Outlook-Vergleichspaar ausgewählt ist */}
      {mergeTarget && (
        <MergePreviewModal
          incoming={mergeTarget.incoming}
          existing={mergeTarget.existing}
          language={language}
          onClose={() => setMergeTarget(null)}
        />
      )}
    </div>
  );
}
