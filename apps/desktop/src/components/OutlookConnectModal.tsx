/**
 * @file OutlookConnectModal.tsx
 * @description Zentraler Anmeldedialog zum Verknüpfen eines Zielkontos mit dem Importassistenten:
 * wahlweise über E-Mail/Passwort-SMTP-Direktversand, Microsoft 365 / Outlook.com (OAuth PKCE),
 * lokales Windows Outlook Classic (COM-Automatisierung) oder ein risikofreies Demo-Konto.
 * Wichtigkeit: Bündelt alle Authentifizierungswege an einer Stelle, speichert optionale Azure-App-IDs
 * persistent lokal und blendet bei Fehlern der Microsoft-Anmeldung automatisch die Azure-Konfiguration ein.
 * Zusammenhänge: Wird von `App.tsx` (ausgelöst über `Header.tsx` oder `SaveStep.tsx`) geöffnet,
 * verwendet `getSavedMicrosoftConfig`/`saveMicrosoftConfig` aus `services/graphClient.ts` sowie
 * Übersetzungen aus `i18n.ts`.
 */

import { useState } from 'react';
import {
  Check,
  CloudUpload,
  Copy,
  KeyRound,
  Laptop,
  Loader2,
  Lock,
  Mail,
  Settings2,
  Sparkles,
  X,
} from 'lucide-react';
import { translations, type Language } from '../i18n';
import { getSavedMicrosoftConfig, saveMicrosoftConfig } from '../services/graphClient';

/**
 * Eingabe-Props für das `OutlookConnectModal`.
 * Übergibt die unterschiedlichen Login-Strategien aus `App.tsx` sowie die Close-Funktion.
 */
interface OutlookConnectModalProps {
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Startet den Microsoft-OAuth-PKCE-Flow mit Client-ID, Tenant-ID und optionalem Login-Hint. */
  onLoginMicrosoft: (clientId: string, tenantId: string, loginHint?: string) => Promise<void>;
  /** Meldet eine E-Mail-Adresse samt Passwort (optional mit SMTP-Host/-Port) für direkten vCard-Versand an. */
  onLoginEmailPassword: (creds: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  }) => Promise<void>;
  /** Verbindet per Electron-PowerShell-Bridge mit dem lokal installierten Windows Outlook Classic. */
  onLoginLocalOutlook: () => Promise<void>;
  /** Aktiviert eine simulierte Demo-Sitzung ohne echte Kontozugangsdaten. */
  onLoginDemo: () => Promise<void>;
  /** Schließt den Anmeldedialog. */
  onClose: () => void;
}

/** Feste Loopback-Redirect-URI für die Azure-App-Registrierung beim OAuth-PKCE-Login. */
const REDIRECT_URI = 'http://localhost:45892/callback';

/**
 * Modaler Verbindungsdialog mit E-Mail-/SMTP-, Microsoft-OAuth-, Windows-COM- und Demo-Anmeldung.
 * @param props Login-Callbacks, Sprache und Close-Handler aus `App.tsx`.
 * @returns Modales Overlay mit Formular- und Schnellverbindungs-Optionen.
 */
export function OutlookConnectModal({
  language,
  onLoginMicrosoft,
  onLoginEmailPassword,
  onLoginLocalOutlook,
  onLoginDemo,
  onClose,
}: OutlookConnectModalProps) {
  // Lokalisierte Dialogtexte laden
  const t = translations[language].connectModal;
  // Zuvor gespeicherte oder aus Vite-Umgebungsvariablen geladene Azure-App-Daten abrufen
  const saved = getSavedMicrosoftConfig();

  // Zustände für das E-Mail- & Passwort-SMTP-Formular
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showSmtpAdvanced, setShowSmtpAdvanced] = useState(false);
  const [smtpHost, setSmtpHost] = useState('');
  const [smtpPort, setSmtpPort] = useState('587');

  // Zustände für Microsoft OAuth PKCE und optionale Azure-App-Konfiguration
  const [clientId, setClientId] = useState(saved.clientId);
  const [tenantId, setTenantId] = useState(saved.tenantId || 'common');
  const [showAzureConfig, setShowAzureConfig] = useState(false);
  const [copiedUri, setCopiedUri] = useState(false);

  // Kennzeichnet den aktuell laufenden Verbindungsversuch, um Doppel-Submits zu sperren
  const [connecting, setConnecting] = useState<'email' | 'ms' | 'local' | 'demo' | null>(null);
  // Sichtbare Fehlermeldung bei fehlgeschlagenem Login-Versuch
  const [error, setError] = useState<string | null>(null);

  // Lokale Outlook-COM-Automatisierung steht ausschließlich auf Windows-Desktop-Builds bereit
  const isWindowsDesktop =
    typeof window !== 'undefined' && window.kontaktDesktop?.platform === 'win32';

  /**
   * Kopiert die Loopback-Redirect-URI für Azure Entra ID in die Zwischenablage
   * und blendet kurzzeitig eine Kopier-Bestätigung ein.
   */
  const handleCopyRedirect = async () => {
    // Zwischenablage-Zugriff absichern, falls Browser-Berechtigungen eingeschränkt sind
    try {
      await navigator.clipboard.writeText(REDIRECT_URI);
      setCopiedUri(true);
      setTimeout(() => setCopiedUri(false), 1800);
    } catch {
      // Clipboard optional
    }
  };

  /**
   * Validiert das E-Mail-/Passwort-Formular, meldet die SMTP-Sitzung an und schließt bei Erfolg den Dialog.
   * @param e Formular-Submit-Ereignis.
   */
  const handleEmailSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    // Ohne ausgefüllte Pflichtfelder keinen Login-Request auslösen
    if (!email.trim() || !password) return;
    setError(null);
    setConnecting('email');
    // SMTP-Anmeldung absichern und etwaige Zugangs-/Serverfehler im Dialog anzeigen
    try {
      await onLoginEmailPassword({
        email: email.trim(),
        password,
        smtpHost: smtpHost.trim() || undefined,
        smtpPort: smtpPort ? Number(smtpPort) : undefined,
      });
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  /**
   * Startet die Microsoft-365-/Outlook.com-Anmeldung über OAuth PKCE.
   * Speichert vorab Client- und Tenant-ID und klappt bei Fehlern die Azure-Einstellungen auf.
   */
  const handleMicrosoftButton = async () => {
    setError(null);
    saveMicrosoftConfig({ clientId, tenantId });
    setConnecting('ms');
    // OAuth-Anmeldung absichern und bei fehlender/fehlerhafter App-ID die Azure-Hilfe öffnen
    try {
      await onLoginMicrosoft(
        clientId.trim(),
        tenantId.trim() || 'common',
        email.trim() || undefined,
      );
      onClose();
    } catch (err) {
      setShowAzureConfig(true);
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  /**
   * Verbindet die Anwendung mit einer lokal laufenden Windows-Outlook-Classic-Instanz.
   */
  const handleLocalConnect = async () => {
    setError(null);
    setConnecting('local');
    // Lokalen COM-Verbindungsaufbau gegen fehlendes Outlook oder IPC-Fehler absichern
    try {
      await onLoginLocalOutlook();
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  /**
   * Aktiviert den lokalen Demo-Modus zum risikofreien Testen ohne echtes Konto.
   */
  const handleDemoConnect = async () => {
    setError(null);
    setConnecting('demo');
    // Demo-Initialisierung gegen unerwartete Fehler absichern
    try {
      await onLoginDemo();
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[92vh] w-full max-w-xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        {/* Kopfbereich */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div>
            <h3 className="text-lg font-semibold text-slate-900 dark:text-slate-100">
              {t.title}
            </h3>
            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">{t.subtitle}</p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Hauptbereich */}
        <div className="flex-1 space-y-5 overflow-y-auto px-6 py-5">
          {/* Fehlermeldung eines fehlgeschlagenen Verbindungsversuchs anzeigen */}
          {error && (
            <div className="rounded-xl border border-red-200 bg-red-50 p-3.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
              {error}
            </div>
          )}

          {/* Weg 1: Normale Anmeldung mit E-Mail & Passwort */}
          <form
            onSubmit={handleEmailSubmit}
            className="space-y-3 rounded-2xl border border-slate-200 bg-slate-50/70 p-4 dark:border-slate-700 dark:bg-slate-900/40"
          >
            <div>
              <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                {t.emailSectionTitle}
              </h4>
              <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                {t.emailSectionDesc}
              </p>
            </div>

            <div className="grid gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 flex items-center gap-1 text-[11px] font-medium text-slate-600 dark:text-slate-400">
                  <Mail className="h-3 w-3" />
                  {t.emailLabel}
                </label>
                <input
                  type="email"
                  required
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder={t.emailPlaceholder}
                  className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                />
              </div>
              <div>
                <label className="mb-1 flex items-center gap-1 text-[11px] font-medium text-slate-600 dark:text-slate-400">
                  <Lock className="h-3 w-3" />
                  {t.passwordLabel}
                </label>
                <input
                  type="password"
                  required
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="••••••••"
                  className="w-full rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                />
              </div>
            </div>

            {/* Optionale erweiterte SMTP-Host- und Port-Felder auf Wunsch einblenden */}
            {showSmtpAdvanced && (
              <div className="grid gap-2 sm:grid-cols-3">
                <div className="sm:col-span-2">
                  <input
                    type="text"
                    value={smtpHost}
                    onChange={(e) => setSmtpHost(e.target.value)}
                    placeholder={t.smtpHostPlaceholder}
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                  />
                </div>
                <div>
                  <input
                    type="number"
                    value={smtpPort}
                    onChange={(e) => setSmtpPort(e.target.value)}
                    placeholder="587"
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                  />
                </div>
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <button
                type="submit"
                disabled={connecting !== null || !email.trim() || !password}
                className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2 text-xs font-semibold text-white shadow-sm hover:bg-slate-800 disabled:opacity-45 dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
              >
                {/* Spinner während laufender SMTP-Prüfung anzeigen */}
                {connecting === 'email' ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Mail className="h-3.5 w-3.5" />
                )}
                {connecting === 'email' ? t.emailConnecting : t.emailLoginBtn}
              </button>

              <button
                type="button"
                onClick={() => setShowSmtpAdvanced((v) => !v)}
                className="text-[11px] font-medium text-slate-500 hover:text-slate-800 dark:text-slate-400 dark:hover:text-slate-200"
              >
                {/* Umschaltbeschriftung für erweiterte SMTP-Einstellungen */}
                {showSmtpAdvanced ? t.smtpHide : t.smtpShow}
              </button>
            </div>
          </form>

          {/* Trenner zwischen E-Mail-Login und Direktbuttons */}
          <div className="relative flex items-center justify-center">
            <div className="h-px w-full bg-slate-200 dark:bg-slate-700" />
            <span className="absolute bg-white px-3 text-[11px] font-medium text-slate-400 uppercase dark:bg-[#1e222a]">
              {t.orDivider}
            </span>
          </div>

          {/* Weg 2: Direkt per Button anmelden */}
          <div className="space-y-3">
            <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              {t.buttonSectionTitle}
            </h4>

            <div className="grid gap-2.5 sm:grid-cols-2">
              <button
                type="button"
                disabled={connecting !== null}
                onClick={handleMicrosoftButton}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-[#0078d4] px-4 py-3 text-xs font-semibold text-white shadow-sm hover:bg-[#106ebe] disabled:opacity-50 dark:bg-[#4cc2ff] dark:text-slate-950"
              >
                {/* Lade-Spinner beim Warten auf Microsoft-OAuth-Browser-Callback */}
                {connecting === 'ms' ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <CloudUpload className="h-4 w-4" />
                )}
                {connecting === 'ms' ? t.msConnecting : t.msLoginBtn}
              </button>

              <button
                type="button"
                disabled={connecting !== null || !isWindowsDesktop}
                onClick={handleLocalConnect}
                title={!isWindowsDesktop ? t.localWindowsOnly : undefined}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-3 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-45"
              >
                {/* Lade-Spinner beim Prüfen der lokalen Outlook-COM-Schnittstelle */}
                {connecting === 'local' ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <Laptop className="h-4 w-4" />
                )}
                {connecting === 'local' ? t.localConnecting : t.localBtn}
              </button>
            </div>

            {/* Hinweis einblenden, wenn lokales Windows Outlook auf Nicht-Windows-Systemen nicht verfügbar ist */}
            {!isWindowsDesktop && (
              <p className="text-[11px] text-amber-700 dark:text-amber-300">
                {t.localWindowsOnly}
              </p>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <button
                type="button"
                onClick={() => setShowAzureConfig((v) => !v)}
                className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-500 hover:text-[#0078d4] dark:text-slate-400 dark:hover:text-[#4cc2ff]"
              >
                <Settings2 className="h-3.5 w-3.5" />
                {showAzureConfig ? t.configToggleHide : t.configToggleShow}
              </button>

              <button
                type="button"
                disabled={connecting !== null}
                onClick={handleDemoConnect}
                className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
              >
                {/* Spinner während der Demo-Daten-Initialisierung */}
                {connecting === 'demo' ? (
                  <Loader2 className="h-3 w-3 animate-spin" />
                ) : (
                  <Sparkles className="h-3 w-3" />
                )}
                {t.demoBtn}
              </button>
            </div>

            {/* Ausklappbare Azure-App-Registrierungskonfiguration (Client-ID, Tenant-ID, Redirect-URI) */}
            {showAzureConfig && (
              <div className="space-y-3 rounded-xl border border-slate-200 bg-slate-50 p-3.5 dark:border-slate-700 dark:bg-slate-900/70">
                <div className="grid gap-3 sm:grid-cols-2">
                  <div>
                    <label className="mb-1 flex items-center gap-1 text-[11px] font-medium text-slate-600 dark:text-slate-400">
                      <KeyRound className="h-3 w-3" />
                      {t.clientIdLabel}
                    </label>
                    <input
                      type="text"
                      value={clientId}
                      onChange={(e) => {
                        setClientId(e.target.value);
                        saveMicrosoftConfig({ clientId: e.target.value, tenantId });
                      }}
                      placeholder={t.clientIdPlaceholder}
                      className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-400">
                      {t.tenantIdLabel}
                    </label>
                    <input
                      type="text"
                      value={tenantId}
                      onChange={(e) => {
                        setTenantId(e.target.value);
                        saveMicrosoftConfig({ clientId, tenantId: e.target.value });
                      }}
                      placeholder="common"
                      className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg bg-white px-2.5 py-1.5 text-[11px] text-slate-600 dark:bg-slate-800/80 dark:text-slate-300">
                  <div className="min-w-0 flex-1 truncate">
                    <span className="font-medium">{t.redirectLabel} </span>
                    <code className="font-mono text-[#0078d4] dark:text-[#4cc2ff]">
                      {REDIRECT_URI}
                    </code>
                  </div>
                  <button
                    type="button"
                    onClick={handleCopyRedirect}
                    className="inline-flex shrink-0 items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                  >
                    {/* Kopier-Rückmeldung mit grünem Häkchen oder Kopier-Symbol darstellen */}
                    {copiedUri ? (
                      <>
                        <Check className="h-3 w-3 text-emerald-600" />
                        {t.copied}
                      </>
                    ) : (
                      <>
                        <Copy className="h-3 w-3" />
                        {t.copy}
                      </>
                    )}
                  </button>
                </div>

                <p className="text-[11px] text-slate-500 dark:text-slate-400">{t.azureHint}</p>
              </div>
            )}
          </div>
        </div>

        {/* Fußbereich */}
        <div className="flex justify-end border-t border-slate-200 px-6 py-3.5 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="rounded-xl border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            {t.close}
          </button>
        </div>
      </div>
    </div>
  );
}
