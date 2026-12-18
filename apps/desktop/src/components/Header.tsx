import { BookUser, CheckCircle2, Globe, LogOut, Moon, Sun } from 'lucide-react';
import { translations, type Language } from '../i18n';
import type { MicrosoftSession } from '../services/graphClient';

export type WizardStep = 1 | 2 | 3;

interface HeaderProps {
  step: WizardStep;
  onSelectStep: (step: WizardStep) => void;
  hasContacts: boolean;
  language: Language;
  onToggleLanguage: () => void;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  session: MicrosoftSession | null;
  onDisconnect: () => void;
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
  onDisconnect,
}: HeaderProps) {
  const t = translations[language];

  const steps: Array<{ id: WizardStep; label: string; enabled: boolean }> = [
    { id: 1, label: t.steps.upload, enabled: true },
    { id: 2, label: t.steps.review, enabled: hasContacts },
    { id: 3, label: t.steps.save, enabled: hasContacts },
  ];

  return (
    <header className="sticky top-0 z-20 border-b border-slate-200/80 bg-white/90 backdrop-blur-md dark:border-slate-800 dark:bg-[#1e222a]/90">
      <div className="mx-auto flex max-w-6xl items-center justify-between gap-4 px-6 py-3.5">
        {/* Brand */}
        <div className="flex items-center gap-3">
          <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-[#0078d4] text-white shadow-sm">
            <BookUser className="h-5 w-5" />
          </div>
          <div>
            <h1 className="text-base font-semibold leading-tight text-slate-900 dark:text-slate-100">
              {t.appName}
            </h1>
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
          {session ? (
            <div className="hidden items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs text-emerald-800 sm:flex dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-300">
              <span className="h-2 w-2 rounded-full bg-emerald-500" />
              <span className="max-w-[160px] truncate font-medium">
                {session.mode === 'demo' ? t.header.demoMode : session.userEmail}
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
          ) : null}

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
