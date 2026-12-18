/**
 * @file HistoryModal.tsx
 * @description Verlauf- und Backup-Dialog (`App.tsx`), der jederzeit über den Header erreichbar ist.
 * Ermöglicht vollständige Sicherungsexporte des verbundenen Outlook-Adressbuchs (VCF, XLSX, CSV)
 * sowie das 1-Klick-Rückgängigmachen vergangener Synchronisationen und den Download gespeicherter
 * vCard-Backup-Schnappschüsse.
 * Wichtigkeit: Schützt die Datenintegrität durch explizite Modus-Prüfung vor dem Undo, damit
 * produktive Outlook-Änderungen niemals fälschlich gegen eine Demo- oder fremde Sitzung als
 * rückgängig gemacht abgehakt werden.
 * Zusammenhänge: Wird von `App.tsx` eingebunden, kommuniziert mit `services/graphClient.ts`
 * (`fetchExistingOutlookContacts`, `saveLocalExport`, `undoOutlookSync`), nutzt `outlookContactToInternal`
 * aus `@kontakt-import/shared` sowie Texte aus `i18n.ts`.
 */

import { useState } from 'react';
import {
  CheckCircle2,
  Download,
  History,
  Loader2,
  RotateCcw,
  ShieldCheck,
  X,
} from 'lucide-react';
import { outlookContactToInternal, type ImportHistoryEntry } from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import {
  fetchExistingOutlookContacts,
  saveLocalExport,
  undoOutlookSync,
  type ExportFormat,
  type MicrosoftSession,
} from '../services/graphClient';

/**
 * Eingabe-Props für das `HistoryModal`.
 * Stellt Verlaufsliste, aktive Sitzung sowie Callbacks für Demo-Fallback und Undo-Status bereit.
 */
interface HistoryModalProps {
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Aktuell verbundene Sitzung (`live`, `local-outlook`, `email-smtp` oder `demo`) bzw. `null`. */
  session: MicrosoftSession | null;
  /** Chronologisch absteigende Liste aller persistierten Import-Läufe. */
  history: ImportHistoryEntry[];
  /** Erstellt bei Bedarf eine Demo-Sitzung (z. B. für Backup-Demo oder Undo von Demo-Läufen). */
  onEnsureDemoSession: () => Promise<MicrosoftSession>;
  /** Markiert einen Verlaufs-Eintrag nach fehlerfreiem Undo dauerhaft als rückgängig gemacht. */
  onMarkUndone: (entryId: string) => void;
  /** Callback zum Schließen des Verlaufsdialogs. */
  onClose: () => void;
}

/**
 * Dialog für Outlook-Gesamtbackups und 1-Klick-Undo vergangener Sync-Läufe.
 * @param props Verlaufsdaten, aktuelle Sitzung und Steuerungs-Callbacks aus `App.tsx`.
 * @returns Modales Overlay mit Backup-Leiste und chronologischer Verlaufsliste.
 */
export function HistoryModal({
  language,
  session,
  history,
  onEnsureDemoSession,
  onMarkUndone,
  onClose,
}: HistoryModalProps) {
  // Lokalisierte Texte für den Verlauf- und Backup-Dialog laden
  const t = translations[language].history;
  // Zeigt an, ob gerade ein Komplett-Backup des Adressbuchs abgerufen und exportiert wird
  const [backingUp, setBackingUp] = useState(false);
  // ID des Eintrags, für den aktuell ein Rückgängig-Lauf ausgeführt wird
  const [undoingId, setUndoingId] = useState<string | null>(null);
  // Status- oder Fehlermeldung für den letzten Backup- oder Undo-Vorgang
  const [feedback, setFeedback] = useState<string | null>(null);

  /**
   * Lädt das vollständige Adressbuch aus der aktiven Outlook-Sitzung (oder Demo-Fallback)
   * und exportiert alle Kontakte als lokale Sicherungsdatei im gewählten Format.
   * @param format Gewünschtes Exportformat (`vcf`, `xlsx` oder `csv`).
   */
  const handleFullOutlookBackup = async (format: ExportFormat) => {
    setBackingUp(true);
    setFeedback(null);
    // Abruf, Konvertierung und lokalen Dateidownload gegen Netz- oder API-Fehler absichern
    try {
      // Ohne verbundene Sitzung automatisch in den Demo-Modus fallen, damit Backup testbar bleibt
      const activeSession = session ?? (await onEnsureDemoSession());
      const existing = await fetchExistingOutlookContacts(activeSession);
      // Jeden abgerufenen Outlook-Bestandskontakt ins einheitliche interne Kontaktformat überführen
      const internal = existing.map((oc) => outlookContactToInternal(oc, 'Outlook-Backup'));
      await saveLocalExport(internal, format, {
        defaultBaseName: `outlook-backup-${new Date().toISOString().slice(0, 10)}`,
      });
    } catch (err) {
      setFeedback(err instanceof Error ? err.message : String(err));
    } finally {
      setBackingUp(false);
    }
  };

  /**
   * Macht einen Sync-Eintrag rückgängig. Verhindert, dass echte Live-/Lokal-Imports
   * im falschen Konto oder per Demo-Fallback fälschlich als rückgängig gemacht markiert werden.
   * @param entry Ausgewählter Verlaufs-Eintrag mit IDs neu angelegter und Snapshots geänderter Kontakte.
   */
  const handleUndo = async (entry: ImportHistoryEntry) => {
    setUndoingId(entry.id);
    setFeedback(null);
    // Undo-Aufruf über Graph/COM/Demo und die Statusrückmeldung absichern
    try {
      let activeSession: MicrosoftSession | null = session;
      // Demo-Läufe dürfen jederzeit über eine Demo-Sitzung zurückgerollt werden
      if (entry.mode === 'demo') {
        activeSession =
          session?.mode === 'demo' ? session : await onEnsureDemoSession();
      } else if (!activeSession || activeSession.mode !== entry.mode) {
        // Echten Outlook-Sync niemals gegen eine falsche oder Demo-Sitzung als undone abhaken
        setFeedback(t.undoSessionMismatch.replace('{mode}', entry.mode));
        return;
      }

      const res = await undoOutlookSync(activeSession, entry);
      // Eintrag nur bei vollständig fehlerfreier Wiederherstellung als erledigt markieren
      if (res.errors.length === 0) {
        onMarkUndone(entry.id);
        setFeedback(
          t.undoSummary
            .replace('{label}', t.undoneLabel)
            .replace('{deleted}', String(res.deleted))
            .replace('{restored}', String(res.restored)),
        );
      } else {
        setFeedback(
          t.undoErrorSummary
            .replace('{count}', String(res.errors.length))
            .replace('{errors}', res.errors.join(' | ')),
        );
      }
    } catch (err) {
      setFeedback(err instanceof Error ? err.message : String(err));
    } finally {
      setUndoingId(null);
    }
  };

  /**
   * Speichert die im Verlaufs-Eintrag hinterlegte vCard-Sicherungskopie auf der Festplatte.
   * Verwendet in Electron den nativen Speicherdialog und im Browser einen temporären Blob-Download.
   * @param entry Verlaufs-Eintrag mit Zeitstempel und gespeicherter `backupVCard`.
   */
  const downloadBackupVCard = async (entry: ImportHistoryEntry) => {
    // Im Desktop-Kontext nativen Datei-Speicherdialog nutzen
    if (window.kontaktDesktop?.saveTextFile) {
      await window.kontaktDesktop.saveTextFile({
        defaultName: `backup-${entry.timestamp.slice(0, 10)}.vcf`,
        content: entry.backupVCard,
        filterName: 'vCard Backup',
        extension: 'vcf',
      });
      return;
    }
    const blob = new Blob([entry.backupVCard], { type: 'text/vcard;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `backup-${entry.timestamp.slice(0, 10)}.vcf`;
    a.click();
    // Kurze Verzögerung verhindert abgeschnittene Browser-Downloads vor der Freigabe
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[88vh] w-full max-w-3xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <History className="h-5 w-5 text-[#0078d4] dark:text-[#4cc2ff]" />
            <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">
              {t.title}
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-6 overflow-y-auto px-6 py-5">
          {/* Bereich für sofortiges Vollbackup des verbundenen Outlook-Bestands */}
          <div className="rounded-xl border border-emerald-200 bg-emerald-50/70 p-4 dark:border-emerald-900/60 dark:bg-emerald-950/30">
            <div className="flex items-start gap-2.5">
              <ShieldCheck className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600 dark:text-emerald-400" />
              <div>
                <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                  {t.outlookBackupTitle}
                </h4>
                <p className="mt-0.5 text-xs text-slate-600 dark:text-slate-400">
                  {t.outlookBackupDesc}
                </p>
                <div className="mt-3 flex flex-wrap gap-2">
                  <button
                    type="button"
                    disabled={backingUp}
                    onClick={() => handleFullOutlookBackup('vcf')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-white px-3 py-1.5 text-xs font-medium text-slate-800 shadow-2xs hover:bg-slate-50 dark:bg-slate-800 dark:text-slate-100"
                  >
                    {/* Lade-Spinner anzeigen, während das Adressbuch abgerufen wird */}
                    {backingUp ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Download className="h-3.5 w-3.5" />
                    )}
                    {backingUp ? t.backingUp : t.backupNowVcf}
                  </button>
                  <button
                    type="button"
                    disabled={backingUp}
                    onClick={() => handleFullOutlookBackup('xlsx')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-white px-3 py-1.5 text-xs font-medium text-slate-800 shadow-2xs hover:bg-slate-50 dark:bg-slate-800 dark:text-slate-100"
                  >
                    <Download className="h-3.5 w-3.5" />
                    {t.backupNowXlsx}
                  </button>
                  <button
                    type="button"
                    disabled={backingUp}
                    onClick={() => handleFullOutlookBackup('csv')}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-white px-3 py-1.5 text-xs font-medium text-slate-800 shadow-2xs hover:bg-slate-50 dark:bg-slate-800 dark:text-slate-100"
                  >
                    <Download className="h-3.5 w-3.5" />
                    {t.backupNowCsv}
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* Statusmeldung nach einem Backup- oder Undo-Vorgang einblenden */}
          {feedback && (
            <div className="rounded-xl border border-blue-200 bg-blue-50 px-4 py-2.5 text-xs text-blue-900 dark:border-blue-900/60 dark:bg-blue-950/40 dark:text-blue-200">
              {feedback}
            </div>
          )}

          {/* Liste vergangener Import-Läufe */}
          <div>
            <h4 className="mb-3 text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.pastImportsTitle}
            </h4>
            {/* Leeren Zustand oder chronologische Verlaufsliste rendern */}
            {history.length === 0 ? (
              <div className="rounded-xl border border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800">
                {t.emptyHistory}
              </div>
            ) : (
              <div className="space-y-3">
                {/* Durchläuft alle gespeicherten Synchronisationsläufe */}
                {history.map((entry) => (
                  <div
                    key={entry.id}
                    className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 p-4 dark:border-slate-800"
                  >
                    <div className="space-y-1">
                      <div className="flex flex-wrap items-center gap-2">
                        <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                          {new Date(entry.timestamp).toLocaleString(
                            language === 'de' ? 'de-DE' : 'en-US',
                          )}
                        </span>
                        <span className="rounded bg-slate-100 px-2 py-0.5 text-[10px] font-medium text-slate-600 dark:bg-slate-800 dark:text-slate-300">
                          {entry.folderName}
                        </span>
                        {/* Status-Badge einblenden, sobald dieser Import vollständig zurückgerollt wurde */}
                        {entry.undone && (
                          <span className="inline-flex items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[10px] font-medium text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                            <CheckCircle2 className="h-3 w-3" />
                            {t.undoneLabel}
                          </span>
                        )}
                      </div>
                      <p className="text-xs text-slate-500 dark:text-slate-400">
                        {entry.sourceFiles.join(', ')} · +{entry.report.created} / ↻
                        {entry.report.updated} / ⏭ {entry.report.skipped}
                      </p>
                    </div>

                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => downloadBackupVCard(entry)}
                        className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200"
                      >
                        <Download className="h-3.5 w-3.5" />
                        {t.downloadBackup}
                      </button>

                      {/* Undo-Button nur anbieten, solange noch nicht zurückgerollt und wiederherstellbare IDs/Snapshots existieren */}
                      {!entry.undone &&
                        (entry.createdOutlookIds.length > 0 ||
                          entry.updatedSnapshots.length > 0) && (
                          <button
                            type="button"
                            disabled={undoingId === entry.id}
                            onClick={() => handleUndo(entry)}
                            className="inline-flex items-center gap-1 rounded-lg border border-amber-300 bg-amber-50 px-2.5 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100 disabled:opacity-40 dark:border-amber-800 dark:bg-amber-950/50 dark:text-amber-200"
                          >
                            {/* Dreh-Icon anzeigen, während genau dieser Eintrag rückgängig gemacht wird */}
                            {undoingId === entry.id ? (
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                            ) : (
                              <RotateCcw className="h-3.5 w-3.5" />
                            )}
                            {t.undoAction}
                          </button>
                        )}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>

        <div className="flex justify-end border-t border-slate-200 px-6 py-3.5 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="rounded-xl bg-slate-900 px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 dark:bg-slate-100 dark:text-slate-900"
          >
            {t.close}
          </button>
        </div>
      </div>
    </div>
  );
}
