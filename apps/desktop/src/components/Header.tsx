import {
  BookUser,
  Check,
  CheckCircle2,
  DownloadCloud,
  Globe,
  History,
  Loader2,
  LogIn,
  LogOut,
  Moon,
  RefreshCw,
  Sun,
} from 'lucide-react';
import { translations, type Language } from '../i18n';
import type { MicrosoftSession } from '../services/graphClient';

export type WizardStep = 1 | 2 | 3;

export interface HeaderUpdateState {
  status: string;
  version?: string;
  currentVersion?: string;
  message?: string;
}

interface HeaderProps {
  step: WizardStep;
  onSelectStep: (step: WizardStep) => void;
  hasContacts: boolean;
  language: Language;
  onToggleLanguage: () => void;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  session: MicrosoftSession | null;
  onOpenConnectModal: () => void;
  onDisconnect: () => void;
  historyCount: number;
  onOpenHistory: () => void;
  appVersion: string;
  updateState?: HeaderUpdateState | null;
  onCheckUpdates: () => void;
  onInstallUpdate?: () => void;
}

export function Header({
  step,
  onSelectStep,
  hasContacts,
  language,
  onToggleLanguage,
  darkMode,
  onToggleDarkMode,
  session,
  onOpenConnectModal,
  onDisconnect,
  historyCount,
  onOpenHistory,
  appVersion,
  updateState,
  onCheckUpdates,
  onInstallUpdate,
}: HeaderProps) {
  const t = translations[language];

  const steps: Array<{ id: WizardStep; label: string; enabled: boolean }> = [
    { id: 1, label: t.steps.upload, enabled: true },
    { id: 2, label: t.steps.review, enabled: hasContacts },
    { id: 3, label: t.steps.save, enabled: hasContacts },
  ];

  const isUpdateReady =
    updateState?.status === 'available' || updateState?.status === 'downloaded';
  const isUpdating =
    updateState?.status === 'downloading' ||
    updateState?.status === 'installing' ||
    updateState?.status === 'restarting';
  const isCheckingUpdate = updateState?.status === 'checking';

  return (
    <header className="sticky top-0 z-20 border-b border-slate-200/80 bg-white/90 backdrop-blur-md dark:border-slate-800 dark:bg-[#1e222a]/90">
      <div className="mx-auto flex max-w-6xl items-center justify-between gap-4 px-6 py-3.5">
        {/* Brand */}
        <div className="flex items-center gap-3">
          <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-[#0078d4] text-white shadow-sm">
            <BookUser className="h-5 w-5" />
          </div>
          <div>
            <div className="flex items-center gap-1.5">
              <h1 className="text-base font-semibold leading-tight text-slate-900 dark:text-slate-100">
                {t.appName}
              </h1>
              <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-500 dark:bg-slate-800 dark:text-slate-400">
                v{appVersion}
              </span>
            </div>
            <p className="text-xs text-slate-500 dark:text-slate-400">{t.subtitle}</p>
          </div>
        </div>

        {/* 3-Step Fluent Stepper */}
        <nav className="hidden items-center gap-1 rounded-xl bg-slate-100 p-1 md:flex dark:bg-slate-800/80">
          {steps.map((s) => {
            const active = step === s.id;
            const completed = step > s.id;
            return (
              <button
                key={s.id}
                type="button"
                disabled={!s.enabled}
                onClick={() => onSelectStep(s.id)}
                className={`flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-xs font-medium transition-all ${
                  active
                    ? 'bg-white text-[#0078d4] shadow-xs dark:bg-slate-700 dark:text-[#4cc2ff]'
                    : completed
                      ? 'text-emerald-700 hover:bg-white/60 dark:text-emerald-400 dark:hover:bg-slate-700/60'
                      : s.enabled
                        ? 'text-slate-600 hover:bg-white/60 dark:text-slate-300 dark:hover:bg-slate-700/60'
                        : 'cursor-not-allowed text-slate-400 dark:text-slate-500'
                }`}
              >
                {completed && <CheckCircle2 className="h-3.5 w-3.5" />}
                <span>{s.label}</span>
              </button>
            );
          })}
        </nav>

        {/* Right Controls */}
        <div className="flex items-center gap-2">
          {isUpdateReady && onInstallUpdate ? (
            <button
              type="button"
              onClick={onInstallUpdate}
              title={updateState?.message}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-2.5 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-emerald-700"
            >
              <DownloadCloud className="h-3.5 w-3.5" />
              <span>
                {t.header.updateInstallNow.replace('{version}', updateState?.version || '')}
              </span>
            </button>
          ) : isUpdating ? (
            <span
              title={updateState?.message}
              className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1.5 text-xs font-medium text-emerald-700 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-300"
            >
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
              <span>{t.header.updatingNow}</span>
            </span>
          ) : (
            <button
              type="button"
              onClick={onCheckUpdates}
              disabled={isCheckingUpdate}
              title={updateState?.message || t.header.checkUpdates}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              {isCheckingUpdate ? (
                <RefreshCw className="h-3.5 w-3.5 animate-spin text-[#0078d4] dark:text-[#4cc2ff]" />
              ) : updateState?.status === 'up-to-date' ? (
                <Check className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
              ) : (
                <RefreshCw className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
              )}
              <span className="hidden lg:inline">
                {isCheckingUpdate
                  ? t.header.checkingUpdates
                  : updateState?.status === 'up-to-date'
                    ? t.header.upToDate
                    : t.header.checkUpdates}
              </span>
            </button>
          )}

          <button
            type="button"
            onClick={onOpenHistory}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            <History className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
            <span className="hidden sm:inline">{t.header.historyButton}</span>
            {historyCount > 0 && (
              <span className="rounded-full bg-[#0078d4]/15 px-1.5 py-0.2 text-[10px] font-semibold text-[#0078d4] dark:bg-[#4cc2ff]/20 dark:text-[#4cc2ff]">
                {historyCount}
              </span>
            )}
          </button>

          {session ? (
            <div className="hidden items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs text-emerald-800 sm:flex dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-300">
              <span className="h-2 w-2 rounded-full bg-emerald-500" />
              <span className="max-w-[160px] truncate font-medium">
                {session.mode === 'demo'
                  ? t.header.demoMode
                  : session.mode === 'local-outlook'
                    ? session.userEmail || t.header.localOutlookMode
                    : session.userEmail}
              </span>
              <button
                type="button"
                onClick={onDisconnect}
                title={t.header.disconnect}
                className="ml-1 rounded p-0.5 text-emerald-700 hover:bg-emerald-200/60 dark:text-emerald-300 dark:hover:bg-emerald-900"
              >
                <LogOut className="h-3.5 w-3.5" />
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={onOpenConnectModal}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0078d4] px-3 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950 dark:hover:bg-[#70d0ff]"
            >
              <LogIn className="h-3.5 w-3.5" />
              <span>{t.header.loginButton}</span>
            </button>
          )}

          <button
            type="button"
            onClick={onToggleLanguage}
            className="flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            title="Sprache wechseln / Switch language"
          >
            <Globe className="h-3.5 w-3.5" />
            <span>{language.toUpperCase()}</span>
          </button>

          <button
            type="button"
            onClick={onToggleDarkMode}
            className="rounded-lg border border-slate-200 bg-white p-1.5 text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            title="Hell / Dunkel"
          >
            {darkMode ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
          </button>
        </div>
      </div>
    </header>
  );
}
