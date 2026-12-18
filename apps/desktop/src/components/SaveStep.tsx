import { useRef, useState } from 'react';
import {
  ArrowLeft,
  CheckCircle2,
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

interface SaveStepProps {
  contacts: Contact[];
  outlookContacts: OutlookExistingContact[];
  language: Language;
  session: MicrosoftSession | null;
  folders: OutlookFolder[];
  onOpenConnectModal: () => void;
  onLoginLocalOutlook: () => Promise<void>;
  onLoginDemo: () => Promise<void>;
  onCreateFolder: (name: string) => Promise<OutlookFolder>;
  onSyncCompleted: (entry: ImportHistoryEntry) => void;
  onSyncUndone: (entryId: string) => void;
  onBack: () => void;
  onStartNew: () => void;
}

export function SaveStep({
  contacts,
  outlookContacts,
  language,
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
  const t = translations[language].save;
  const selectedContacts = contacts.filter((c) => c.selected);

  const [selectedFolder, setSelectedFolder] = useState<string>(folders[0]?.id || 'default');
  const [showNewFolder, setShowNewFolder] = useState(false);
  const [newFolderName, setNewFolderName] = useState('');
  const [creatingFolder, setCreatingFolder] = useState(false);

  const [categoriesInput, setCategoriesInput] = useState('');
  const [authError, setAuthError] = useState<string | null>(null);
  const [isSyncing, setIsSyncing] = useState(false);
  const [progress, setProgress] = useState<SyncProgress | null>(null);
  const [report, setReport] = useState<SyncReport | null>(null);
  const [lastEntry, setLastEntry] = useState<ImportHistoryEntry | null>(null);
  const [isUndoing, setIsUndoing] = useState(false);
  const syncAbortRef = useRef<AbortController | null>(null);

  // Fallback Email & Export Options
  const [emailTo, setEmailTo] = useState(session?.mode === 'email-smtp' ? session.userEmail : '');
  const [sendingEmail, setSendingEmail] = useState(false);
  const [emailFeedback, setEmailFeedback] = useState<{ ok: boolean; text: string } | null>(null);
  const [vCardVersion, setVCardVersion] = useState<VCardVersion>('3.0');
  const [zipNaming, setZipNaming] = useState<'fullname' | 'lastname_first' | 'company_name'>(
    'fullname',
  );

  const handleLocalOutlookLogin = async () => {
    setAuthError(null);
    try {
      await onLoginLocalOutlook();
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    }
  };

  const handleCreateFolder = async () => {
    if (!newFolderName.trim()) return;
    setCreatingFolder(true);
    setAuthError(null);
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

  const handleSyncAll = async () => {
    if (!session) return;
    const controller = new AbortController();
    syncAbortRef.current = controller;

    setIsSyncing(true);
    setReport(null);
    setLastEntry(null);
    setAuthError(null);

    const extraCategories = categoriesInput
      .split(',')
      .map((c) => c.trim())
      .filter(Boolean);

    const folderName =
      folders.find((f) => f.id === selectedFolder)?.displayName || 'Kontakte';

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

  const handleStopSync = () => {
    syncAbortRef.current?.abort();
  };

  const handleUndoLast = async () => {
    if (!session || !lastEntry || lastEntry.undone) return;
    setIsUndoing(true);
    try {
      await undoOutlookSync(session, lastEntry);
      setLastEntry({ ...lastEntry, undone: true });
      onSyncUndone(lastEntry.id);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : String(err));
    } finally {
      setIsUndoing(false);
    }
  };

  const sendEmailToAddress = async (recipient: string) => {
    const clean = recipient.trim();
    if (!clean) return;
    setSendingEmail(true);
    setEmailFeedback(null);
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
              onClick={onOpenConnectModal}
              className="inline-flex items-center gap-2 rounded-xl bg-[#0078d4] px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
            >
              <CloudUpload className="h-4 w-4" />
              {t.openConnectModal}
            </button>
            <button
              type="button"
              onClick={handleLocalOutlookLogin}
              className="inline-flex items-center gap-2 rounded-xl border border-emerald-600/40 bg-emerald-50 px-4 py-2.5 text-sm font-medium text-emerald-800 hover:bg-emerald-100 dark:border-emerald-700 dark:bg-emerald-950/50 dark:text-emerald-200 dark:hover:bg-emerald-900/60"
            >
              <Laptop className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
              {t.loginLocalOutlook}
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
                className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-45"
              >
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
            {/* Folder & Category Options */}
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
                  {folders.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.displayName}
                    </option>
                  ))}
                </select>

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

            {/* Progress Bar */}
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

            {/* Report + 1-Click Undo */}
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
                  {lastEntry && !lastEntry.undone && (
                    <button
                      type="button"
                      disabled={isUndoing}
                      onClick={handleUndoLast}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-white px-3 py-1 text-xs font-medium text-amber-900 hover:bg-amber-50 dark:border-amber-800 dark:bg-slate-900 dark:text-amber-300"
                    >
                      {isUndoing ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <RotateCcw className="h-3.5 w-3.5" />
                      )}
                      {isUndoing ? t.undoing : t.undoButton}
                    </button>
                  )}
                </div>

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
                className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-6 py-3 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-40"
              >
                {isSyncing ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Play className="h-4 w-4 fill-current" />
                )}
                {t.startSync} ({selectedContacts.length})
              </button>

              <button
                type="button"
                disabled={!isSyncing}
                onClick={handleStopSync}
                className={`inline-flex items-center gap-2 rounded-xl px-5 py-3 text-sm font-semibold transition-colors ${
                  isSyncing
                    ? 'bg-red-600 text-white shadow-sm hover:bg-red-700'
                    : 'cursor-not-allowed border border-slate-200 bg-slate-100 text-slate-400 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-500'
                }`}
              >
                <Square className="h-4 w-4 fill-current" />
                {t.stopSync}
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

      {/* Fallback & Extended Export Center */}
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

        {/* vCard Version & ZIP Naming Controls */}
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

        {/* All Export Buttons */}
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
    </div>
  );
}
