/**
 * @file SaveStep.tsx
 * @description Schritt 3 des 3-Schritt-Assistenten: Ziel-Synchronisation und Exportzentrum.
 * Ermöglicht das direkte Übertragen der ausgewählten Kontakte nach Microsoft 365 / Outlook.com
 * (Graph API), ins lokale Windows Outlook Classic (COM-Bridge) oder ins Demo-Konto – inklusive
 * Zielordner-Auswahl/-Erstellung, Zusatzkategorien, Live-Fortschritt, Abbruch, Abschlussbericht
 * und 1-Klick-Undo. Stellt außerdem direkten E-Mail-Versand (SMTP/Desktop) sowie sieben lokale
 * Datei-Exporte (vCard 2.1/3.0/4.0, Einzel-vCard-ZIP, Excel, Outlook-CSV, Google-CSV, LDIF, PDF)
 * bereit.
 * Wichtigkeit: Bildet den produktiven Abschluss des Imports und kapselt Abbruchsteuerung sowie
 * sofortige Fehler- und Rückgängig-Kontrolle.
 * Zusammenhänge: Wird von `App.tsx` gerendert, nutzt `services/graphClient.ts` (`syncContactsToOutlook`,
 * `undoOutlookSync`, `sendFallbackEmail`, `saveLocalExport`), Typen aus `@kontakt-import/shared`
 * sowie Übersetzungen aus `i18n.ts`.
 */

import { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  CloudUpload,
  Download,
  FileArchive,
  FileSpreadsheet,
  Folder,
  FolderPlus,
  Laptop,
  Loader2,
  Mail,
  Play,
  Printer,
  RotateCcw,
  ShieldCheck,
  Sparkles,
  Square,
  Tag,
} from 'lucide-react';
import type {
  Contact,
  ImportHistoryEntry,
  OutlookExistingContact,
  OutlookFolder,
  SyncProgress,
  SyncReport,
  VCardVersion,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import {
  saveLocalExport,
  sendFallbackEmail,
  syncContactsToOutlook,
  undoOutlookSync,
  type MicrosoftSession,
} from '../services/graphClient';

/**
 * Eingabe-Props für `SaveStep`.
 * Stellt selektierbare Kontakte, aktive Sitzung, Zielordner und Sync-/Verlaufs-Callbacks aus `App.tsx` bereit.
 */
interface SaveStepProps {
  /** Vollständige Kontaktliste aus Schritt 2 (es werden nur Kontakte mit `selected === true` übertragen). */
  contacts: Contact[];
  /** Vorhandene Outlook-Bestandskontakte für Smart-Merge-Updates während der Synchronisation. */
  outlookContacts: OutlookExistingContact[];
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Aktiviert die reduzierte, besonders klare Oberfläche (Geführter Modus). */
  guidedMode?: boolean;
  /** Aktive Sitzung (`live`, `local-outlook`, `email-smtp`, `demo`) oder `null`, falls nicht angemeldet. */
  session: MicrosoftSession | null;
  /** Verfügbare Zielordner des verbundenen Outlook-Kontos. */
  folders: OutlookFolder[];
  /** Öffnet das `OutlookConnectModal` zum Verknüpfen oder Wechseln eines Kontos. */
  onOpenConnectModal: () => void;
  /** Startet die Direktverbindung zum lokal installierten Windows Outlook Classic. */
  onLoginLocalOutlook: () => Promise<void>;
  /** Startet den lokalen Demo-Modus zum risikofreien Testen. */
  onLoginDemo: () => Promise<void>;
  /** Legt im verbundenen Konto einen neuen Outlook-Kontaktordner an. */
  onCreateFolder: (name: string) => Promise<OutlookFolder>;
  /** Übergibt einen erfolgreich oder abgebrochen abgeschlossenen Sync-Eintrag an den Verlauf in `App.tsx`. */
  onSyncCompleted: (entry: ImportHistoryEntry) => void;
  /** Aktualisiert den Verlauf, sobald ein Sync über den 1-Klick-Undo zurückgerollt wurde. */
  onSyncUndone: (entryId: string) => void;
  /** Kehrt zur Prüfansicht (Schritt 2) zurück. */
  onBack: () => void;
  /** Setzt den kompletten Assistenten für einen neuen Importlauf zurück. */
  onStartNew: () => void;
}

/**
 * Abschluss- und Export-Ansicht zum Übertragen oder Herunterladen der vorbereiteten Kontakte.
 * @param props Kontaktbestand, aktive Sitzung, Zielordner und Synchronisations-Callbacks aus `App.tsx`.
 * @returns Gerenderte Zielspeicher-, Fortschritts-, Berichts- und Dateiexport-Ansicht.
 */
export function SaveStep({
  contacts,
  outlookContacts,
  language,
  guidedMode = true,
  session,
  folders,
  onOpenConnectModal,
  onLoginLocalOutlook,
  onLoginDemo,
  onCreateFolder,
  onSyncCompleted,
  onSyncUndone,
  onBack,
  onStartNew,
}: SaveStepProps) {
  // Lokalisierte Texte für den Speichern-/Export-Schritt laden
  const t = translations[language].save;
  // Nur explizit angehakte Kontakte für Sync, E-Mail-Versand und Exporte berücksichtigen
  const selectedContacts = contacts.filter((c) => c.selected);

  // Zustände für Zielordnerauswahl und spontane Ordnererstellung
  const [selectedFolder, setSelectedFolder] = useState<string>(folders[0]?.id || 'default');
  const [showNewFolder, setShowNewFolder] = useState(false);
  const [newFolderName, setNewFolderName] = useState('');
  const [creatingFolder, setCreatingFolder] = useState(false);

  // Zustände für Zusatzkategorien, Sync-Fortschritt, Bericht und 1-Klick-Undo
  const [categoriesInput, setCategoriesInput] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);
  const [isSyncing, setIsSyncing] = useState(false);
  const [progress, setProgress] = useState<SyncProgress | null>(null);
  const [report, setReport] = useState<SyncReport | null>(null);
  const [lastEntry, setLastEntry] = useState<ImportHistoryEntry | null>(null);
  const [isUndoing, setIsUndoing] = useState(false);
  // Abbruch-Controller für einen laufenden Batch-Sync nach Outlook
  const syncAbortRef = useRef<AbortController | null>(null);

  // Zustände für Fallback-E-Mail-Versand und lokale Exportoptionen
  const [emailTo, setEmailTo] = useState(session?.mode === 'email-smtp' ? session.userEmail : '');
  const [sendingEmail, setSendingEmail] = useState(false);
  const [emailFeedback, setEmailFeedback] = useState<{ ok: boolean; text: string } | null>(null);
  const [vCardVersion, setVCardVersion] = useState<VCardVersion>('3.0');
  const [zipNaming, setZipNaming] = useState<'fullname' | 'lastname_first' | 'company_name'>(
    'fullname',
  );
  // Klappt alternative Datei-/E-Mail-Exporte im Geführten Modus erst auf Wunsch aus (Hick’s Law)
  const [showExportCenter, setShowExportCenter] = useState(false);

  // Zielordner automatisch synchronisieren, sobald nach Konto-Wechsel eine neue Ordnerliste eintrifft
  useEffect(() => {
    // Prüfen, ob der bisher ausgewählte Ordner in der neuen Liste noch existiert
    if (!folders.some((f) => f.id === selectedFolder)) {
      setSelectedFolder(folders[0]?.id || 'default');
    }
  }, [folders, selectedFolder]);

  // E-Mail-Zieladresse bei Wechsel in den SMTP-Modus mit der angemeldeten Adresse vorbelegen
  useEffect(() => {
    // Vorbelegung nur im direkten E-Mail-SMTP-Modus durchführen
    if (session?.mode === 'email-smtp' && session.userEmail) {
      setEmailTo(session.userEmail);
    }
  }, [session?.mode, session?.userEmail]);

  /**
   * Verbindet direkt aus Schritt 3 heraus mit dem lokalen Windows Outlook Classic.
   */
  const handleLocalOutlookLogin = async () => {
    setAuthError(null);
    // COM-Login gegen fehlendes Outlook oder IPC-Fehler absichern
    try {
      await onLoginLocalOutlook();
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    }
  };

  /**
   * Erstellt einen neuen Kontaktordner im verbundenen Outlook-Konto und wählt ihn direkt aus.
   */
  const handleCreateFolder = async () => {
    // Leere Ordnernamen vor dem API-Aufruf abfangen
    if (!newFolderName.trim()) return;
    setCreatingFolder(true);
    setAuthError(null);
    // Ordneranlage absichern und neu erstellte Ordner-ID sofort selektieren
    try {
      const created = await onCreateFolder(newFolderName.trim());
      setSelectedFolder(created.id);
      setNewFolderName('');
      setShowNewFolder(false);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    } finally {
      setCreatingFolder(false);
    }
  };

  /**
   * Synchronisiert alle ausgewählten Kontakte inklusive Zusatzkategorien in den gewählten Zielordner.
   * Speichert den Ergebnisbericht sowie den Verlaufseintrag für ein anschließendes 1-Klick-Undo.
   */
  const handleSyncAll = async () => {
    // Ohne aktive Ziel-Sitzung keinen Sync anstoßen
    if (!session) return;
    const controller = new AbortController();
    syncAbortRef.current = controller;

    setIsSyncing(true);
    setReport(null);
    setLastEntry(null);
    setAuthError(null);

    // Kommagetrennte Zusatzkategorien bereinigen und leere Einträge entfernen
    const extraCategories = categoriesInput
      .split(',')
      .map((c) => c.trim())
      .filter(Boolean);

    // Anzeigenamen des gewählten Zielordners für den Verlaufseintrag ermitteln
    const folderName =
      folders.find((f) => f.id === selectedFolder)?.displayName || 'Kontakte';

    // Batch-Synchronisation ausführen und Fehler sowie Controller-Bereinigung sicherstellen
    try {
      const { report: resReport, historyEntry } = await syncContactsToOutlook({
        session,
        contacts: selectedContacts,
        outlookContacts,
        folderId: selectedFolder,
        folderName,
        extraCategories,
        signal: controller.signal,
        onProgress: setProgress,
      });
      setReport(resReport);
      setLastEntry(historyEntry);
      onSyncCompleted(historyEntry);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    } finally {
      syncAbortRef.current = null;
      setIsSyncing(false);
    }
  };

  /**
   * Bricht den laufenden Übertragungsvorgang über den aktiven `AbortController` sauber ab.
   */
  const handleStopSync = () => {
    syncAbortRef.current?.abort();
  };

  /**
   * Macht den letzten Sync rückgängig und markiert ihn nur bei komplett fehlerfreiem Lauf als `undone`.
   */
  const handleUndoLast = async () => {
    // Nur bei aktiver Sitzung, vorhandenem Eintrag und noch nicht erfolgtem Undo ausführen
    if (!session || !lastEntry || lastEntry.undone) return;
    setIsUndoing(true);
    setAuthError(null);
    // Rückrollvorgang absichern und Teilfehler dem Nutzer transparent melden
    try {
      const res = await undoOutlookSync(session, lastEntry);
      // Nur vollständig erfolgreiche Rollbacks als erledigt abhaken
      if (res.errors.length === 0) {
        setLastEntry({ ...lastEntry, undone: true });
        onSyncUndone(lastEntry.id);
      } else {
        setAuthError(t.undoPartialError.replace('{errors}', res.errors.join(' | ')));
      }
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    } finally {
      setIsUndoing(false);
    }
  };

  /**
   * Verschickt die ausgewählten Kontakte als `.vcf`-Anhang an die angegebene Empfängeradresse.
   * @param recipient Ziel-E-Mail-Adresse (aus SMTP-Konto oder manueller Eingabe).
   */
  const sendEmailToAddress = async (recipient: string) => {
    const clean = recipient.trim();
    // Leere Zieladresse nicht absenden
    if (!clean) return;
    setSendingEmail(true);
    setEmailFeedback(null);
    // E-Mail-Versand gegen SMTP-/Netzwerkfehler absichern
    try {
      const res = await sendFallbackEmail({
        to: clean,
        contacts: selectedContacts,
        language,
        session,
      });
      setEmailFeedback({ ok: res.sent, text: res.message });
    } catch (err) {
      setEmailFeedback({
        ok: false,
        text: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setSendingEmail(false);
    }
  };

  /**
   * Verhindert Standard-Submit des Fallback-E-Mail-Formulars und löst den Versand an `emailTo` aus.
   * @param e Formular-Submit-Ereignis.
   */
  const handleSendEmail = async (e: React.FormEvent) => {
    e.preventDefault();
    await sendEmailToAddress(emailTo);
  };

  return (
    <div className="mx-auto max-w-4xl space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-slate-100">
            {t.title}
          </h2>
        </div>
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
        >
          <ArrowLeft className="h-3.5 w-3.5" />
          {t.backToReview}
        </button>
      </div>

      {/* Hauptkarte: Direkte Outlook-Synchronisation bzw. Kontoverbindung */}
      <div className="rounded-2xl border border-[#0078d4]/30 bg-white p-6 shadow-sm dark:border-[#4cc2ff]/30 dark:bg-[#1e222a]">
        <div className="flex items-start gap-3">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#0078d4] text-white">
            <CloudUpload className="h-5 w-5" />
          </div>
          <div>
            <h3 className="text-lg font-semibold text-slate-900 dark:text-slate-100">
              {t.primaryTitle}
            </h3>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{t.primaryDesc}</p>
          </div>
        </div>

        {/* Authentifizierungs-, Ordner- oder Sync-Fehlermeldung prominent anzeigen */}
        {authError && (
          <div className="mt-4 rounded-xl border border-red-200 bg-red-50 p-3.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
            {authError}
          </div>
        )}

        {/* Verzweigung nach Sitzungsstatus: nicht angemeldet, E-Mail-SMTP-Direktversand oder Outlook-Sync */}
        {!session ? (
          <div className="mt-5 flex flex-wrap gap-3">
            <button
              type="button"
              onClick={onOpenConnectModal}
              className={`inline-flex items-center gap-2 rounded-xl bg-[#0078d4] font-bold text-white shadow-md hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950 ${
                guidedMode ? 'min-h-[52px] px-7 py-3 text-base' : 'px-5 py-2.5 text-sm'
              }`}
            >
              <CloudUpload className="h-5 w-5" />
              {t.openConnectModal}
            </button>
            <button
              type="button"
              onClick={handleLocalOutlookLogin}
              className={`inline-flex items-center gap-2 rounded-xl border border-emerald-600/40 bg-emerald-50 font-semibold text-emerald-800 hover:bg-emerald-100 dark:border-emerald-700 dark:bg-emerald-950/50 dark:text-emerald-200 dark:hover:bg-emerald-900/60 ${
                guidedMode ? 'min-h-[52px] px-5 py-3 text-sm' : 'px-4 py-2.5 text-sm'
              }`}
            >
              <Laptop className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
              {t.loginLocalOutlook}
            </button>
            {!guidedMode && (
              <button
                type="button"
                onClick={onLoginDemo}
                className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
              >
                <Sparkles className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
                {t.loginDemo}
              </button>
            )}
          </div>
        ) : session.mode === 'email-smtp' ? (
          <div className="mt-5 space-y-4 rounded-xl border border-emerald-200 bg-emerald-50/70 p-4 dark:border-emerald-900/60 dark:bg-emerald-950/30">
            <p className="text-xs leading-relaxed text-emerald-900 dark:text-emerald-200">
              {t.emailSessionDesc.replace('{email}', session.userEmail)}
            </p>
            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                disabled={sendingEmail || selectedContacts.length === 0}
                onClick={() => sendEmailToAddress(session.userEmail)}
                className={`inline-flex items-center gap-2 rounded-xl bg-emerald-600 font-bold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-45 ${
                  guidedMode ? 'min-h-[52px] px-6 py-3 text-base' : 'px-5 py-2.5 text-sm'
                }`}
              >
                {/* Spinner während des aktiven SMTP-Versands anzeigen */}
                {sendingEmail ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Mail className="h-4 w-4" />
                )}
                {t.sendDirectNow.replace('{email}', session.userEmail)} ({selectedContacts.length})
              </button>
              <button
                type="button"
                onClick={onOpenConnectModal}
                className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <CloudUpload className="h-3.5 w-3.5" />
                {t.switchToOutlookDirect}
              </button>
            </div>
            {/* Versandbestätigung oder Fehlermeldung im SMTP-Bereich ausgeben */}
            {emailFeedback && (
              <p
                className={`text-xs font-medium ${
                  emailFeedback.ok
                    ? 'text-emerald-700 dark:text-emerald-300'
                    : 'text-red-700 dark:text-red-300'
                }`}
              >
                {emailFeedback.text}
              </p>
            )}
          </div>
        ) : (
          <div className="mt-6 space-y-5">
            {/* Beruhigender Dauer-Login-Hinweis */}
            <div className="inline-flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50/80 px-3.5 py-2 text-xs font-medium text-emerald-900 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-200">
              <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
              <span>
                {language === 'de'
                  ? `Dauerhaft angemeldet als ${session.userName} (${session.userEmail}) — bleibt auch nach dem Schließen gespeichert.`
                  : `Signed in permanently as ${session.userName} (${session.userEmail}) — stays signed in after restart.`}
              </span>
            </div>

            {/* Zielordner- & Kategorien-Optionen */}
            <div className="grid gap-4 sm:grid-cols-2">
              <div>
                <div className="mb-1.5 flex items-center justify-between">
                  <label className="flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-400">
                    <Folder className="h-3.5 w-3.5" />
                    {t.folderLabel}
                  </label>
                  <button
                    type="button"
                    onClick={() => setShowNewFolder((v) => !v)}
                    className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
                  >
                    <FolderPlus className="h-3 w-3" />
                    {t.newFolderButton}
                  </button>
                </div>
                <select
                  value={selectedFolder}
                  onChange={(e) => setSelectedFolder(e.target.value)}
                  className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  {/* Listet alle geladenen Kontaktordner als Zieloptionen auf */}
                  {folders.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.displayName}
                    </option>
                  ))}
                </select>

                {/* Inline-Eingabe zum Anlegen eines neuen Zielordners bei Bedarf einblenden */}
                {showNewFolder && (
                  <div className="mt-2 flex gap-2">
                    <input
                      value={newFolderName}
                      onChange={(e) => setNewFolderName(e.target.value)}
                      placeholder={t.newFolderPlaceholder}
                      className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                    <button
                      type="button"
                      disabled={creatingFolder || !newFolderName.trim()}
                      onClick={handleCreateFolder}
                      className="rounded-lg bg-[#0078d4] px-3 py-1.5 text-xs font-semibold text-white disabled:opacity-40 dark:bg-[#4cc2ff] dark:text-slate-950"
                    >
                      {creatingFolder ? '...' : t.newFolderCreate}
                    </button>
                  </div>
                )}
              </div>

              <div>
                <label className="mb-1.5 flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-400">
                  <Tag className="h-3.5 w-3.5" />
                  {t.categoriesLabel}
                </label>
                <input
                  value={categoriesInput}
                  onChange={(e) => setCategoriesInput(e.target.value)}
                  placeholder={t.categoriesPlaceholder}
                  className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                />
              </div>
            </div>

            {/* Live-Fortschrittsbalken während des Synchronisationslaufs */}
            {isSyncing && progress && (
              <div className="space-y-2 rounded-xl bg-slate-50 p-4 dark:bg-slate-900/60">
                <div className="flex items-center justify-between gap-2 text-xs font-medium text-slate-700 dark:text-slate-300">
                  <span className="flex items-center gap-2 truncate">
                    <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin text-[#0078d4]" />
                    {t.saving} ({progress.currentName})
                  </span>
                  <div className="flex shrink-0 items-center gap-2">
                    <span>
                      {progress.current} / {progress.total}
                    </span>
                    <button
                      type="button"
                      onClick={handleStopSync}
                      className="inline-flex items-center gap-1 rounded-lg bg-red-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-red-700"
                    >
                      <Square className="h-3 w-3 fill-current" />
                      {t.stopSync}
                    </button>
                  </div>
                </div>
                <div className="h-2 overflow-hidden rounded-full bg-slate-200 dark:bg-slate-700">
                  <div
                    className="h-full bg-[#0078d4] transition-all dark:bg-[#4cc2ff]"
                    style={{ width: `${Math.round((progress.current / progress.total) * 100)}%` }}
                  />
                </div>
              </div>
            )}

            {/* Abschlussbericht inklusive Zähler und 1-Klick-Undo */}
            {report && (
              <div
                className={`rounded-xl border p-4 ${
                  report.aborted
                    ? 'border-amber-200 bg-amber-50 dark:border-amber-900/60 dark:bg-amber-950/40'
                    : 'border-emerald-200 bg-emerald-50 dark:border-emerald-900/60 dark:bg-emerald-950/40'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div
                    className={`flex items-center gap-2 text-sm font-semibold ${
                      report.aborted
                        ? 'text-amber-900 dark:text-amber-200'
                        : 'text-emerald-900 dark:text-emerald-200'
                    }`}
                  >
                    <CheckCircle2
                      className={`h-4 w-4 ${
                        report.aborted
                          ? 'text-amber-600 dark:text-amber-400'
                          : 'text-emerald-600 dark:text-emerald-400'
                      }`}
                    />
                    {report.aborted ? t.reportAbortedTitle : t.reportTitle}
                  </div>
                  {/* 1-Klick-Undo anzeigen, solange ein Verlaufseintrag vorhanden und noch nicht zurückgerollt ist */}
                  {lastEntry && !lastEntry.undone && (
                    <button
                      type="button"
                      disabled={isUndoing}
                      onClick={handleUndoLast}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-white px-3 py-1 text-xs font-medium text-amber-900 hover:bg-amber-50 dark:border-amber-800 dark:bg-slate-900 dark:text-amber-300"
                    >
                      {/* Dreh-Spinner anzeigen, solange die Rückgängig-Operation läuft */}
                      {isUndoing ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <RotateCcw className="h-3.5 w-3.5" />
                      )}
                      {isUndoing ? t.undoing : t.undoButton}
                    </button>
                  )}
                </div>

                {/* Bestätigungshinweis anzeigen, nachdem der letzte Sync rückgängig gemacht wurde */}
                {lastEntry?.undone && (
                  <p className="mt-2 text-xs font-medium text-amber-800 dark:text-amber-300">
                    ✓ {t.undoneBadge}
                  </p>
                )}

                <div className="mt-3 grid grid-cols-2 gap-2 sm:grid-cols-4">
                  <div className="rounded-lg bg-white/80 px-3 py-2 text-center dark:bg-slate-900/60">
                    <div className="text-lg font-bold text-emerald-700 dark:text-emerald-400">
                      {report.created}
                    </div>
                    <div className="text-[11px] text-slate-500">{t.reportCreated}</div>
                  </div>
                  <div className="rounded-lg bg-white/80 px-3 py-2 text-center dark:bg-slate-900/60">
                    <div className="text-lg font-bold text-blue-700 dark:text-blue-400">
                      {report.updated}
                    </div>
                    <div className="text-[11px] text-slate-500">{t.reportUpdated}</div>
                  </div>
                  <div className="rounded-lg bg-white/80 px-3 py-2 text-center dark:bg-slate-900/60">
                    <div className="text-lg font-bold text-slate-700 dark:text-slate-300">
                      {report.skipped}
                    </div>
                    <div className="text-[11px] text-slate-500">{t.reportSkipped}</div>
                  </div>
                  <div className="rounded-lg bg-white/80 px-3 py-2 text-center dark:bg-slate-900/60">
                    <div className="text-lg font-bold text-red-600 dark:text-red-400">
                      {report.errors.length}
                    </div>
                    <div className="text-[11px] text-slate-500">{t.reportErrors}</div>
                  </div>
                </div>
                {/* Einzelne Fehlerzeilen aus dem Sync-Bericht auflisten, falls Fehler aufgetreten sind */}
                {report.errors.length > 0 && (
                  <ul className="mt-3 space-y-1 text-xs text-red-700 dark:text-red-300">
                    {/* Durchläuft alle fehlgeschlagenen Kontakte mit Fehlergrund */}
                    {report.errors.map((e) => (
                      <li key={e.contactId}>
                        • {e.displayName}: {e.message}
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            )}

            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                disabled={isSyncing || selectedContacts.length === 0}
                onClick={handleSyncAll}
                className={`inline-flex items-center gap-2 rounded-xl bg-emerald-600 font-bold text-white shadow-md hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-40 ${
                  guidedMode ? 'min-h-[54px] px-7 py-3.5 text-base' : 'px-6 py-3 text-sm'
                }`}
              >
                {/* Spinner während laufender Synchronisation, sonst Start-Symbol */}
                {isSyncing ? (
                  <Loader2 className="h-5 w-5 animate-spin" />
                ) : (
                  <Play className="h-5 w-5 fill-current" />
                )}
                {t.startSync} ({selectedContacts.length})
              </button>

              <button
                type="button"
                disabled={!isSyncing}
                onClick={handleStopSync}
                className={`inline-flex items-center gap-2 rounded-xl font-semibold transition-colors ${
                  guidedMode ? 'min-h-[54px] px-5 py-3.5 text-sm' : 'px-5 py-3 text-sm'
                } ${
                  isSyncing
                    ? 'bg-red-600 text-white shadow-sm hover:bg-red-700'
                    : 'cursor-not-allowed border border-slate-200 bg-slate-100 text-slate-400 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-500'
                }`}
              >
                <Square className="h-4 w-4 fill-current" />
                {t.stopSync}
              </button>

              {/* Neustart-Schaltfläche erst nach abgeschlossenem oder abgebrochenem Sync anbieten */}
              {report && (
                <button
                  type="button"
                  onClick={onStartNew}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 px-4 py-3 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                >
                  <RotateCcw className="h-4 w-4" />
                  {t.startNew}
                </button>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Fallback-E-Mail-Versand & Erweitertes Datei-Exportzentrum (im Geführten Modus sauber einklappbar) */}
      <div className="rounded-2xl border border-slate-200 bg-white shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
        {guidedMode ? (
          <button
            type="button"
            onClick={() => setShowExportCenter((v) => !v)}
            className="flex w-full items-center justify-between px-6 py-4 text-left text-sm font-semibold text-slate-700 hover:bg-slate-50 dark:text-slate-200 dark:hover:bg-slate-800/40"
          >
            <span>
              {language === 'de'
                ? 'Oder als Datei auf dem PC / per E-Mail speichern (vCard, Excel, CSV, PDF)'
                : 'Or save as file on PC / send by email (vCard, Excel, CSV, PDF)'}
            </span>
            {showExportCenter ? (
              <ChevronUp className="h-4 w-4 text-slate-400" />
            ) : (
              <ChevronDown className="h-4 w-4 text-slate-400" />
            )}
          </button>
        ) : null}

        {(!guidedMode || showExportCenter) && (
          <div className={guidedMode ? 'border-t border-slate-100 p-6 dark:border-slate-800' : 'p-6'}>
            <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">
              {t.fallbackTitle}
            </h3>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{t.fallbackDesc}</p>

            <form onSubmit={handleSendEmail} className="mt-4 flex flex-wrap gap-2">
              <input
                type="email"
                required
                value={emailTo}
                onChange={(e) => setEmailTo(e.target.value)}
                placeholder={t.emailPlaceholder}
                className="min-w-[240px] flex-1 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
              />
              <button
                type="submit"
                disabled={sendingEmail || selectedContacts.length === 0}
                className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2 text-sm font-medium text-white hover:bg-slate-800 disabled:opacity-40 dark:bg-slate-100 dark:text-slate-900"
              >
                {/* Spinner während laufendem Fallback-E-Mail-Versand anzeigen */}
                {sendingEmail ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Mail className="h-4 w-4" />
                )}
                {sendingEmail ? t.sendingEmail : t.sendEmailButton}
              </button>
        </form>

        {/* Rückmeldung des E-Mail-Versands (z. B. SMTP gesendet oder Download-Hinweis) einblenden */}
        {emailFeedback && (
          <p
            className={`mt-2.5 text-xs ${
              emailFeedback.ok
                ? 'text-emerald-700 dark:text-emerald-400'
                : 'text-amber-700 dark:text-amber-300'
            }`}
          >
            {emailFeedback.text}
          </p>
        )}

        {/* vCard-Versions- & ZIP-Benennungsoptionen */}
        <div className="mt-5 flex flex-wrap items-center gap-4 border-t border-slate-100 pt-4 text-xs dark:border-slate-800">
          <div className="flex items-center gap-2">
            <span className="font-medium text-slate-600 dark:text-slate-400">
              {t.vcardVersionLabel}
            </span>
            <select
              value={vCardVersion}
              onChange={(e) => setVCardVersion(e.target.value as VCardVersion)}
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="3.0">vCard 3.0 (Standard)</option>
              <option value="4.0">vCard 4.0 (Modern / CRM)</option>
              <option value="2.1">vCard 2.1 (Legacy)</option>
            </select>
          </div>

          <div className="flex items-center gap-2">
            <span className="font-medium text-slate-600 dark:text-slate-400">
              {t.zipNamingLabel}
            </span>
            <select
              value={zipNaming}
              onChange={(e) =>
                setZipNaming(
                  e.target.value as 'fullname' | 'lastname_first' | 'company_name',
                )
              }
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
            >
              <option value="fullname">{t.zipNamingFull}</option>
              <option value="lastname_first">{t.zipNamingLastFirst}</option>
              <option value="company_name">{t.zipNamingCompany}</option>
            </select>
          </div>
        </div>

        {/* Schaltflächen für alle unterstützten lokalen Exportformate */}
        <div className="mt-3 flex flex-wrap gap-2">
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'vcf', { vCardVersion })}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadVcf}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() =>
              saveLocalExport(selectedContacts, 'vcf-zip', { vCardVersion, zipNaming })
            }
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <FileArchive className="h-3.5 w-3.5" />
            {t.downloadVcfZip}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'xlsx')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" />
            {t.downloadXlsx}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'csv')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadCsv}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'google-csv')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadGoogleCsv}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'ldif')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadLdif}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'pdf')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Printer className="h-3.5 w-3.5" />
            {t.downloadPdf}
          </button>
        </div>

        <p className="mt-3 text-xs text-slate-500 dark:text-slate-400">{t.fallbackHint}</p>
          </div>
        )}
      </div>
    </div>
  );
}
