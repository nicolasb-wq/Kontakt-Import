import { useState } from 'react';
import {
  ArrowLeft,
  CheckCircle2,
  CloudUpload,
  Download,
  Folder,
  Loader2,
  Mail,
  RotateCcw,
  Sparkles,
  Tag,
} from 'lucide-react';
import type { Contact, OutlookFolder, SyncProgress, SyncReport } from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import {
  saveLocalExport,
  sendFallbackEmail,
  syncContactsToOutlook,
  type MicrosoftSession,
} from '../services/graphClient';

interface SaveStepProps {
  contacts: Contact[];
  language: Language;
  session: MicrosoftSession | null;
  folders: OutlookFolder[];
  onLoginMicrosoft: () => Promise<void>;
  onLoginDemo: () => Promise<void>;
  onBack: () => void;
  onStartNew: () => void;
}

export function SaveStep({
  contacts,
  language,
  session,
  folders,
  onLoginMicrosoft,
  onLoginDemo,
  onBack,
  onStartNew,
}: SaveStepProps) {
  const t = translations[language].save;
  const selectedContacts = contacts.filter((c) => c.selected);

  const [selectedFolder, setSelectedFolder] = useState<string>(folders[0]?.id || 'default');
  const [categoriesInput, setCategoriesInput] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);
  const [isSyncing, setIsSyncing] = useState(false);
  const [progress, setProgress] = useState<SyncProgress | null>(null);
  const [report, setReport] = useState<SyncReport | null>(null);

  // Fallback Email & Export State
  const [emailTo, setEmailTo] = useState('');
  const [sendingEmail, setSendingEmail] = useState(false);
  const [emailFeedback, setEmailFeedback] = useState<{ ok: boolean; text: string } | null>(null);

  const handleMicrosoftLogin = async () => {
    setAuthError(null);
    try {
      await onLoginMicrosoft();
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    }
  };

  const handleSyncAll = async () => {
    if (!session) return;
    setIsSyncing(true);
    setReport(null);
    setAuthError(null);

    const extraCategories = categoriesInput
      .split(',')
      .map((c) => c.trim())
      .filter(Boolean);

    try {
      const result = await syncContactsToOutlook({
        session,
        contacts: selectedContacts,
        folderId: selectedFolder,
        extraCategories,
        onProgress: setProgress,
      });
      setReport(result);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    } finally {
      setIsSyncing(false);
    }
  };

  const handleSendEmail = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!emailTo.trim()) return;
    setSendingEmail(true);
    setEmailFeedback(null);
    try {
      const res = await sendFallbackEmail({
        to: emailTo.trim(),
        contacts: selectedContacts,
        language,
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

      {/* Primary Card: Microsoft Graph 1-Click Sync */}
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

        {authError && (
          <div className="mt-4 rounded-xl border border-red-200 bg-red-50 p-3.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
            {authError}
          </div>
        )}

        {!session ? (
          <div className="mt-5 flex flex-wrap gap-3">
            <button
              type="button"
              onClick={handleMicrosoftLogin}
              className="inline-flex items-center gap-2 rounded-xl bg-[#0078d4] px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
            >
              <CloudUpload className="h-4 w-4" />
              {t.loginMicrosoft}
            </button>
            <button
              type="button"
              onClick={onLoginDemo}
              className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              <Sparkles className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
              {t.loginDemo}
            </button>
          </div>
        ) : (
          <div className="mt-6 space-y-5">
            {/* Folder & Category Options */}
            <div className="grid gap-4 sm:grid-cols-2">
              <div>
                <label className="mb-1.5 flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-400">
                  <Folder className="h-3.5 w-3.5" />
                  {t.folderLabel}
                </label>
                <select
                  value={selectedFolder}
                  onChange={(e) => setSelectedFolder(e.target.value)}
                  className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  {folders.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.displayName}
                    </option>
                  ))}
                </select>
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

            {/* Progress Bar */}
            {isSyncing && progress && (
              <div className="space-y-2 rounded-xl bg-slate-50 p-4 dark:bg-slate-900/60">
                <div className="flex items-center justify-between text-xs font-medium text-slate-700 dark:text-slate-300">
                  <span className="flex items-center gap-2">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#0078d4]" />
                    {t.saving} ({progress.currentName})
                  </span>
                  <span>
                    {progress.current} / {progress.total}
                  </span>
                </div>
                <div className="h-2 overflow-hidden rounded-full bg-slate-200 dark:bg-slate-700">
                  <div
                    className="h-full bg-[#0078d4] transition-all dark:bg-[#4cc2ff]"
                    style={{ width: `${Math.round((progress.current / progress.total) * 100)}%` }}
                  />
                </div>
              </div>
            )}

            {/* Report */}
            {report && (
              <div className="rounded-xl border border-emerald-200 bg-emerald-50 p-4 dark:border-emerald-900/60 dark:bg-emerald-950/40">
                <div className="flex items-center gap-2 text-sm font-semibold text-emerald-900 dark:text-emerald-200">
                  <CheckCircle2 className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
                  {t.reportTitle}
                </div>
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
                {report.errors.length > 0 && (
                  <ul className="mt-3 space-y-1 text-xs text-red-700 dark:text-red-300">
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
                className="inline-flex items-center gap-2 rounded-xl bg-[#0078d4] px-6 py-3 text-sm font-semibold text-white shadow-sm hover:bg-[#106ebe] disabled:opacity-40 dark:bg-[#4cc2ff] dark:text-slate-950"
              >
                {isSyncing ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <CloudUpload className="h-4 w-4" />
                )}
                {t.saveAllButton} ({selectedContacts.length})
              </button>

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

      {/* Fallback Card: Email & Local Export */}
      <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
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
            {sendingEmail ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <Mail className="h-4 w-4" />
            )}
            {sendingEmail ? t.sendingEmail : t.sendEmailButton}
          </button>
        </form>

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

        <div className="mt-4 flex flex-wrap gap-2.5 border-t border-slate-100 pt-4 dark:border-slate-800">
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'vcf')}
            className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadVcf}
          </button>
          <button
            type="button"
            disabled={selectedContacts.length === 0}
            onClick={() => saveLocalExport(selectedContacts, 'csv')}
            className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.downloadCsv}
          </button>
        </div>

        <p className="mt-3 text-xs text-slate-500 dark:text-slate-400">{t.fallbackHint}</p>
      </div>
    </div>
  );
}
