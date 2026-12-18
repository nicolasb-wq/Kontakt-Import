import { useRef, useState } from 'react';
import {
  ArrowRight,
  ClipboardPaste,
  Download,
  FileSpreadsheet,
  FolderOpen,
  Inbox,
  Loader2,
  Sparkles,
  UploadCloud,
  Wand2,
} from 'lucide-react';
import { createSampleCsvText, createSampleExcelBuffer } from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

interface SourceSummary {
  name: string;
  count: number;
  mode: 'local' | 'ai' | 'heuristic';
}

interface UploadStepProps {
  language: Language;
  isProcessing: boolean;
  isScanningMailbox: boolean;
  contactCount: number;
  sources: SourceSummary[];
  notices: string[];
  onFilesSelected: (files: File[]) => Promise<void>;
  onPickFolder: () => Promise<void>;
  onScanMailbox: () => Promise<void>;
  onPasteSubmit: (text: string) => Promise<void>;
  onLoadSamples: () => void;
  onContinue: () => void;
}

export function UploadStep({
  language,
  isProcessing,
  isScanningMailbox,
  contactCount,
  sources,
  notices,
  onFilesSelected,
  onPickFolder,
  onScanMailbox,
  onPasteSubmit,
  onLoadSamples,
  onContinue,
}: UploadStepProps) {
  const t = translations[language].upload;
  const inputRef = useRef<HTMLInputElement>(null);
  const folderInputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [pastedText, setPastedText] = useState('');

  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const files = Array.from(e.dataTransfer.files);
    if (files.length > 0) {
      await onFilesSelected(files);
    }
  };

  const handleFileInput = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    if (files.length > 0) {
      await onFilesSelected(files);
      e.target.value = '';
    }
  };

  const handleFolderClick = async () => {
    if (window.kontaktDesktop?.pickFolderFiles) {
      await onPickFolder();
    } else {
      folderInputRef.current?.click();
    }
  };

  const downloadSample = async (kind: 'xlsx' | 'csv') => {
    if (kind === 'csv') {
      const text = createSampleCsvText();
      if (window.kontaktDesktop?.saveTextFile) {
        await window.kontaktDesktop.saveTextFile({
          defaultName: 'muster-kontakte.csv',
          content: text,
          filterName: 'CSV Datei',
          extension: 'csv',
        });
        return;
      }
      const blob = new Blob([text], { type: 'text/csv;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'muster-kontakte.csv';
      a.click();
      URL.revokeObjectURL(url);
      return;
    }

    const bytes = createSampleExcelBuffer();
    if (window.kontaktDesktop?.saveBinaryFile) {
      await window.kontaktDesktop.saveBinaryFile({
        defaultName: 'muster-kontakte.xlsx',
        bytes: Array.from(bytes),
        filterName: 'Excel Datei',
        extension: 'xlsx',
      });
      return;
    }
    const blob = new Blob([bytes.slice()], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'muster-kontakte.xlsx';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handlePaste = async () => {
    if (!pastedText.trim()) return;
    await onPasteSubmit(pastedText);
    setPastedText('');
  };

  return (
    <div className="mx-auto max-w-4xl space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h2 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-slate-100">
            {t.title}
          </h2>
          <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{t.description}</p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => downloadSample('xlsx')}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.sampleExcel}
          </button>
          <button
            type="button"
            onClick={() => downloadSample('csv')}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Download className="h-3.5 w-3.5" />
            {t.sampleCsv}
          </button>
          <button
            type="button"
            onClick={onLoadSamples}
            disabled={isProcessing}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            <Wand2 className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
            {t.loadDemoButton}
          </button>
        </div>
      </div>

      {/* Drag & Drop Card */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
        onClick={() => inputRef.current?.click()}
        className={`group cursor-pointer rounded-2xl border-2 border-dashed p-10 text-center transition-all ${
          dragging
            ? 'border-[#0078d4] bg-[#0078d4]/5 dark:border-[#4cc2ff] dark:bg-[#4cc2ff]/10'
            : 'border-slate-300 bg-white hover:border-[#0078d4]/70 hover:bg-slate-50/70 dark:border-slate-700 dark:bg-[#1e222a] dark:hover:border-[#4cc2ff]/70'
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          multiple
          onChange={handleFileInput}
          accept=".csv,.tsv,.xlsx,.xls,.xlsm,.xlsb,.vcf,.vcard,.ldif,.json,.pdf,.docx,.txt,.jpg,.jpeg,.png,.webp"
          className="hidden"
        />
        <input
          ref={folderInputRef}
          type="file"
          multiple
          webkitdirectory=""
          onChange={handleFileInput}
          className="hidden"
        />

        <div className="mx-auto flex h-14 w-14 items-center justify-center rounded-2xl bg-[#0078d4]/10 text-[#0078d4] transition-transform group-hover:scale-105 dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
          {isProcessing ? (
            <Loader2 className="h-7 w-7 animate-spin" />
          ) : (
            <UploadCloud className="h-7 w-7" />
          )}
        </div>

        <p className="mt-4 text-base font-semibold text-slate-900 dark:text-slate-100">
          {isProcessing ? t.processing : t.dropTitle}
        </p>
        <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">{t.dropHint}</p>

        <div className="mt-4 flex justify-center">
          <button
            type="button"
            disabled={isProcessing}
            onClick={(e) => {
              e.stopPropagation();
              handleFolderClick();
            }}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <FolderOpen className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
            {t.pickFolder}
          </button>
        </div>

        <div className="mt-5 flex flex-wrap justify-center gap-2">
          <span className="inline-flex items-center gap-1.5 rounded-full bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
            <FileSpreadsheet className="h-3.5 w-3.5" />
            {t.localBadge}
          </span>
          <span className="inline-flex items-center gap-1.5 rounded-full bg-blue-50 px-3 py-1 text-xs font-medium text-[#0078d4] dark:bg-blue-950/60 dark:text-[#4cc2ff]">
            <Sparkles className="h-3.5 w-3.5" />
            {t.aiBadge}
          </span>
        </div>
      </div>

      {/* Two-Column Secondary Options: Paste + Outlook Mailbox Scan */}
      <div className="grid gap-4 md:grid-cols-2">
        {/* Copy & Paste Card */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-slate-100">
            <ClipboardPaste className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
            <span>{t.pasteTitle}</span>
          </div>
          <textarea
            value={pastedText}
            onChange={(e) => setPastedText(e.target.value)}
            rows={4}
            placeholder={t.pastePlaceholder}
            className="mt-3 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900/60 dark:text-slate-100 dark:focus:border-[#4cc2ff]"
          />
          <div className="mt-3 flex justify-end">
            <button
              type="button"
              disabled={isProcessing || !pastedText.trim()}
              onClick={handlePaste}
              className="inline-flex items-center gap-2 rounded-lg bg-slate-900 px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 disabled:opacity-40 dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
            >
              <Sparkles className="h-3.5 w-3.5" />
              {t.pasteButton}
            </button>
          </div>
        </div>

        {/* Outlook Mailbox Signature Scan */}
        <div className="flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-5 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div>
            <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-slate-100">
              <Inbox className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
              <span>{t.mailboxTitle}</span>
            </div>
            <p className="mt-2 text-xs leading-relaxed text-slate-600 dark:text-slate-400">
              {t.mailboxDesc}
            </p>
          </div>
          <div className="mt-4 flex justify-end">
            <button
              type="button"
              disabled={isScanningMailbox || isProcessing}
              onClick={onScanMailbox}
              className="inline-flex items-center gap-2 rounded-lg border border-[#0078d4]/30 bg-[#0078d4]/10 px-4 py-2 text-xs font-semibold text-[#0078d4] hover:bg-[#0078d4]/15 disabled:opacity-40 dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10 dark:text-[#4cc2ff]"
            >
              {isScanningMailbox ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Inbox className="h-3.5 w-3.5" />
              )}
              {isScanningMailbox ? t.mailboxScanning : t.mailboxButton}
            </button>
          </div>
        </div>
      </div>

      {/* Notices */}
      {notices.length > 0 && (
        <div className="space-y-1.5 rounded-xl border border-amber-200 bg-amber-50 p-4 text-xs text-amber-900 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-200">
          {notices.map((n, i) => (
            <p key={i}>• {n}</p>
          ))}
        </div>
      )}

      {/* Loaded Sources & Continue Bar */}
      {contactCount > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-4 rounded-2xl border border-[#0078d4]/30 bg-[#0078d4]/5 p-5 dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10">
          <div>
            <p className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              {contactCount} {t.contactsFound}
            </p>
            <div className="mt-1.5 flex flex-wrap gap-1.5">
              {sources.map((s, idx) => (
                <span
                  key={`${s.name}-${idx}`}
                  className="rounded-md bg-white px-2 py-0.5 text-xs text-slate-700 shadow-2xs dark:bg-slate-800 dark:text-slate-300"
                >
                  {s.name} ({s.count})
                </span>
              ))}
            </div>
          </div>

          <button
            type="button"
            onClick={onContinue}
            className="inline-flex items-center gap-2 rounded-xl bg-[#0078d4] px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950 dark:hover:bg-[#3aa8e0]"
          >
            {t.continueButton}
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      )}
    </div>
  );
}
