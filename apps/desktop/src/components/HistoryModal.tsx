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

interface HistoryModalProps {
  language: Language;
  session: MicrosoftSession | null;
  history: ImportHistoryEntry[];
  onEnsureDemoSession: () => Promise<MicrosoftSession>;
  onMarkUndone: (entryId: string) => void;
  onClose: () => void;
}

export function HistoryModal({
  language,
  session,
  history,
  onEnsureDemoSession,
  onMarkUndone,
  onClose,
}: HistoryModalProps) {
  const t = translations[language].history;
  const [backingUp, setBackingUp] = useState(false);
  const [undoingId, setUndoingId] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<string | null>(null);

  const handleFullOutlookBackup = async (format: ExportFormat) => {
    setBackingUp(true);
    setFeedback(null);
    try {
      const activeSession = session ?? (await onEnsureDemoSession());
      const existing = await fetchExistingOutlookContacts(activeSession);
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

  const handleUndo = async (entry: ImportHistoryEntry) => {
    setUndoingId(entry.id);
    setFeedback(null);
    try {
      const activeSession = session ?? (await onEnsureDemoSession());
      const res = await undoOutlookSync(activeSession, entry);
      onMarkUndone(entry.id);
      setFeedback(
        `${t.undoneLabel}: ${res.deleted} gelöscht, ${res.restored} wiederhergestellt.`,
      );
    } catch (err) {
      setFeedback(err instanceof Error ? err.message : String(err));
    } finally {
      setUndoingId(null);
    }
  };

  const downloadBackupVCard = async (entry: ImportHistoryEntry) => {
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
    URL.revokeObjectURL(url);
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
          {/* Full Outlook Backup */}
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

          {feedback && (
            <div className="rounded-xl border border-blue-200 bg-blue-50 px-4 py-2.5 text-xs text-blue-900 dark:border-blue-900/60 dark:bg-blue-950/40 dark:text-blue-200">
              {feedback}
            </div>
          )}

          {/* Import History */}
          <div>
            <h4 className="mb-3 text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.pastImportsTitle}
            </h4>
            {history.length === 0 ? (
              <div className="rounded-xl border border-slate-200 p-6 text-center text-xs text-slate-500 dark:border-slate-800">
                {t.emptyHistory}
              </div>
            ) : (
              <div className="space-y-3">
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

                      {!entry.undone &&
                        (entry.createdOutlookIds.length > 0 ||
                          entry.updatedSnapshots.length > 0) && (
                          <button
                            type="button"
                            disabled={undoingId === entry.id}
                            onClick={() => handleUndo(entry)}
                            className="inline-flex items-center gap-1 rounded-lg border border-amber-300 bg-amber-50 px-2.5 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100 disabled:opacity-40 dark:border-amber-800 dark:bg-amber-950/50 dark:text-amber-200"
                          >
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
