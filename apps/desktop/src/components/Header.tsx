/**
 * @file Header.tsx
 * @description Obere Navigations- und Statusleiste des 3-Schritt-Importassistenten (`App.tsx`).
 * Zeigt Anwendungstitel und Version, die 3-Schritt-Fortschrittsanzeige (Hochladen, Prüfen, Speichern),
 * den Update-Status (sauber getrennt zwischen automatischem Hintergrund-Download und fertiger
 * Direktinstallation), Verlauf/Backup-Zugriff, Outlook-Verbindungsstatus, Sprach- und Dark-Mode-Schalter.
 * Wichtigkeit: Bildet die persistente Steuerzentrale über alle Assistentenschritte hinweg und sperrt
 * nachfolgende Schritte zuverlässig, solange noch keine Kontakte geladen wurden.
 * Zusammenhänge: Wird direkt von `App.tsx` gerendert, nutzt Übersetzungen aus `i18n.ts` sowie
 * Sitzungstypen (`MicrosoftSession`) aus `services/graphClient.ts`.
 */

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
  SlidersHorizontal,
  Sparkles,
  Sun,
} from 'lucide-react';
import { translations, type Language } from '../i18n';
import type { MicrosoftSession } from '../services/graphClient';

/** Gültige Schrittnummern im 3-Schritt-Importassistenten (`1` = Upload, `2` = Prüfung, `3` = Speichern). */
export type WizardStep = 1 | 2 | 3;

/**
 * Status-Objekt für die Update-Anzeige in der Kopfzeile.
 * Wird durch `App.tsx` aus IPC-Update-Events (`onUpdateStatus`) oder manuellen Checks befüllt.
 */
export interface HeaderUpdateState {
  /** Aktueller Lebenszyklus-Status des Updaters (z. B. `checking`, `available`, `downloading`, `downloaded`, `up-to-date`). */
  status: string;
  /** Neue verfügbare Zielversion, falls ermittelt. */
  version?: string;
  /** Aktuell laufende Anwendungsversion als Vergleichswert. */
  currentVersion?: string;
  /** Lokalisierte Status- oder Fortschrittsmeldung für Tooltip und Button-Text. */
  message?: string;
  /** Optionaler Fortschritt in Prozent (0–100) für den sichtbaren Update-Balken. */
  progress?: number;
  /** `true` bei Source-Updates oder fertig geladenem electron-updater-Paket; `false` während Background-Download. */
  canInstallDirect?: boolean;
}

/**
 * Eingabe-Props für die `Header`-Komponente.
 * Übergibt Navigationszustand, UI-Einstellungen, Outlook-Sitzung, Verlaufszähler und Update-Callbacks aus `App.tsx`.
 */
interface HeaderProps {
  /** Aktuell aktiver Schritt im Assistenten (1–3). */
  step: WizardStep;
  /** Callback zum Wechseln auf einen freigeschalteten Schritt. */
  onSelectStep: (step: WizardStep) => void;
  /** Kennzeichnet, ob bereits mindestens ein Kontakt geladen ist (schaltet Schritt 2 & 3 frei). */
  hasContacts: boolean;
  /** Aktive UI-Sprache (`de` oder `en`). */
  language: Language;
  /** Schaltet zwischen deutscher und englischer Oberfläche um. */
  onToggleLanguage: () => void;
  /** Aktueller Zustand des dunklen Farbschemas. */
  darkMode: boolean;
  /** Schaltet den Dark Mode um. */
  onToggleDarkMode: () => void;
  /** Kennzeichnet den vereinfachten „Geführten Modus“ (true = Einfach, false = Profi-Ansicht). */
  guidedMode: boolean;
  /** Schaltet zwischen Geführtem Modus und Profi-Ansicht um. */
  onToggleGuidedMode: () => void;
  /** Aktive Outlook-/E-Mail-/Demo-Sitzung oder `null`, falls nicht angemeldet. */
  session: MicrosoftSession | null;
  /** Öffnet das Anmeldemodal (`OutlookConnectModal`). */
  onOpenConnectModal: () => void;
  /** Trennt die aktuelle Sitzung und setzt Outlook-Abgleichsdaten zurück. */
  onDisconnect: () => void;
  /** Anzahl gespeicherter Synchronisationsläufe im Verlauf für das Badge. */
  historyCount: number;
  /** Öffnet den Verlaufs- und Backup-Dialog (`HistoryModal`). */
  onOpenHistory: () => void;
  /** Angezeigte Versionsnummer der Anwendung (z. B. aus Electron `getAppVersion`). */
  appVersion: string;
  /** Optionaler Status des integrierten Auto-Updaters. */
  updateState?: HeaderUpdateState | null;
  /** Startet eine manuelle Suche nach App-Updates. */
  onCheckUpdates: () => void;
  /** Optionaler Callback zur sofortigen Installation eines fertigen Updates. */
  onInstallUpdate?: () => void;
}

/**
 * Obere Navigationsleiste mit Schrittanzeige, Modus-Umschalter (Einfach/Profi), Update-Button, Sitzungsstatus und Theme-Schaltern.
 * @param props Steuerungs- und Anzeigedaten aus `App.tsx`.
 * @returns Gerenderte sticky `<header>`-Leiste der Anwendung.
 */
export function Header({
  step,
  onSelectStep,
  hasContacts,
  language,
  onToggleLanguage,
  darkMode,
  onToggleDarkMode,
  guidedMode,
  onToggleGuidedMode,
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
  // Sprachabhängige Textbausteine für Header-Elemente und Schrittbezeichnungen laden
  const t = translations[language];

  // Schrittdefinitionen inklusive Aktivierungsregel: Prüfen und Speichern erst mit Kontakten freigeben
  const steps: Array<{ id: WizardStep; label: string; enabled: boolean }> = [
    { id: 1, label: t.steps.upload, enabled: true },
    { id: 2, label: t.steps.review, enabled: hasContacts },
    { id: 3, label: t.steps.save, enabled: hasContacts },
  ];

  // Im gepackten Modus erst nach 'downloaded' installieren, im Source-/npx-Modus bereits bei 'available' mit canInstallDirect
  const isUpdateReady =
    updateState?.status === 'downloaded' ||
    (updateState?.status === 'available' && updateState.canInstallDirect !== false);
  // Laufender Download wird erkannt, wenn explizit 'downloading' gemeldet wird oder Electron noch kein fertiges Paket hat
  const isDownloadingUpdate =
    updateState?.status === 'downloading' ||
    (updateState?.status === 'available' && updateState.canInstallDirect === false);
  // Zusammengefasstes Flag für alle aktiven Update-Zwischenzustände (Laden, Installieren, Neustart)
  const isUpdating =
    isDownloadingUpdate ||
    updateState?.status === 'installing' ||
    updateState?.status === 'restarting';
  // Kennzeichnet eine gerade laufende manuelle oder automatische Update-Suche
  const isCheckingUpdate = updateState?.status === 'checking';

  return (
    <header className="sticky top-0 z-20 border-b border-slate-200/80 bg-white/90 backdrop-blur-md dark:border-slate-800 dark:bg-[#1e222a]/90">
      <div className="mx-auto flex max-w-6xl items-center justify-between gap-4 px-6 py-3.5">
        {/* Marke & Version */}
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

        {/* 3-Schritt-Assistent */}
        <nav className="hidden items-center gap-1 rounded-xl bg-slate-100 p-1 md:flex dark:bg-slate-800/80">
          {/* Durchläuft die drei Assistentenschritte und hebt den aktuellen bzw. erledigten Status hervor */}
          {steps.map((s) => {
            // Aktiver Tab entspricht dem aktuellen Wizard-Schritt
            const active = step === s.id;
            // Bereits abgeschlossene Schritte liegen vor dem aktuellen Schritt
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
                {/* Zeigt ein Häkchen bei bereits durchlaufenen vorherigen Schritten */}
                {completed && <CheckCircle2 className="h-3.5 w-3.5" />}
                <span>{s.label}</span>
              </button>
            );
          })}
        </nav>

        {/* Rechte Bedienelemente */}
        <div className="flex items-center gap-2">
          {/* Umschalter zwischen vereinfachtem Geführtem Modus („Einfach“) und Profi-Ansicht */}
          <button
            type="button"
            onClick={onToggleGuidedMode}
            title={
              language === 'de'
                ? guidedMode
                  ? 'Geführter Einfach-Modus aktiv — klicken für Profi-Ansicht mit allen Zusatzoptionen'
                  : 'Profi-Ansicht aktiv — klicken für den einfachen geführten Modus'
                : guidedMode
                  ? 'Guided Simple Mode active — click for Pro View'
                  : 'Pro View active — click for Guided Simple Mode'
            }
            className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-semibold transition-colors ${
              guidedMode
                ? 'border-[#0078d4]/30 bg-[#0078d4]/10 text-[#0078d4] hover:bg-[#0078d4]/15 dark:border-[#4cc2ff]/35 dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]'
                : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200'
            }`}
          >
            {guidedMode ? (
              <Sparkles className="h-3.5 w-3.5" />
            ) : (
              <SlidersHorizontal className="h-3.5 w-3.5" />
            )}
            <span>
              {language === 'de'
                ? guidedMode
                  ? 'Einfach-Modus'
                  : 'Profi-Ansicht'
                : guidedMode
                  ? 'Simple Mode'
                  : 'Pro View'}
            </span>
          </button>

          {/* Update-Steuerung: entweder Direktinstallation anbieten, Fortschritt anzeigen oder Suchbutton rendern */}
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
              <span>
                {/* Unterscheidet Download-Phase vom eigentlichen Installations- und Neustartvorgang */}
                {isDownloadingUpdate
                  ? updateState?.message || t.header.updateDownloading
                  : t.header.updatingNow}
              </span>
            </span>
          ) : (
            <button
              type="button"
              onClick={onCheckUpdates}
              disabled={isCheckingUpdate}
              title={updateState?.message || t.header.checkUpdates}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              {/* Wählt passendes Icon für Suche, aktuellen Stand oder Standard-Prüfaktion */}
              {isCheckingUpdate ? (
                <RefreshCw className="h-3.5 w-3.5 animate-spin text-[#0078d4] dark:text-[#4cc2ff]" />
              ) : updateState?.status === 'up-to-date' ? (
                <Check className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
              ) : (
                <RefreshCw className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
              )}
              <span className="hidden lg:inline">
                {/* Passenden Beschriftungstext für den aktuellen Update-Prüfstatus wählen */}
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
            {/* Zeigt die Anzahl vorhandener Import-Einträge als kompaktes Zähler-Badge an */}
            {historyCount > 0 && (
              <span className="rounded-full bg-[#0078d4]/15 px-1.5 py-0.2 text-[10px] font-semibold text-[#0078d4] dark:bg-[#4cc2ff]/20 dark:text-[#4cc2ff]">
                {historyCount}
              </span>
            )}
          </button>

          {/* Zeigt bei aktiver Sitzung Konto/Modus mit Abmeldebutton, sonst den Anmeldebutton */}
          {session ? (
            <div className="hidden items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-xs text-emerald-800 sm:flex dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-300">
              <span className="h-2 w-2 rounded-full bg-emerald-500" />
              <span className="max-w-[160px] truncate font-medium">
                {/* Formatiert den Kontonamen abhängig vom Sitzungsmodus (Demo, lokales Outlook oder Graph/SMTP) */}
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
            title={t.header.toggleLanguageTitle}
          >
            <Globe className="h-3.5 w-3.5" />
            <span>{language.toUpperCase()}</span>
          </button>

          <button
            type="button"
            onClick={onToggleDarkMode}
            className="rounded-lg border border-slate-200 bg-white p-1.5 text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            title={t.header.toggleThemeTitle}
          >
            {/* Wechselt das Theme-Symbol passend zum aktuell aktiven Erscheinungsbild */}
            {darkMode ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
          </button>
        </div>
      </div>
    </header>
  );
}
