import { useState } from 'react';
import {
  Check,
  CloudUpload,
  Copy,
  KeyRound,
  Laptop,
  Loader2,
  Settings2,
  Sparkles,
  X,
} from 'lucide-react';
import { translations, type Language } from '../i18n';
import { getSavedMicrosoftConfig, saveMicrosoftConfig } from '../services/graphClient';

interface OutlookConnectModalProps {
  language: Language;
  onLoginMicrosoft: (clientId: string, tenantId: string) => Promise<void>;
  onLoginLocalOutlook: () => Promise<void>;
  onLoginDemo: () => Promise<void>;
  onClose: () => void;
}

const REDIRECT_URI = 'http://localhost:45892/callback';

export function OutlookConnectModal({
  language,
  onLoginMicrosoft,
  onLoginLocalOutlook,
  onLoginDemo,
  onClose,
}: OutlookConnectModalProps) {
  const t = translations[language].connectModal;
  const saved = getSavedMicrosoftConfig();

  const [clientId, setClientId] = useState(saved.clientId);
  const [tenantId, setTenantId] = useState(saved.tenantId || 'common');
  const [showConfig, setShowConfig] = useState(!saved.clientId);
  const [copiedUri, setCopiedUri] = useState(false);
  const [connecting, setConnecting] = useState<'ms' | 'local' | 'demo' | null>(null);
  const [error, setError] = useState<string | null>(null);

  const isWindowsDesktop =
    typeof window !== 'undefined' && window.kontaktDesktop?.platform === 'win32';

  const handleCopyRedirect = async () => {
    try {
      await navigator.clipboard.writeText(REDIRECT_URI);
      setCopiedUri(true);
      setTimeout(() => setCopiedUri(false), 1800);
    } catch {
      // Clipboard fallback optional
    }
  };

  const handleMicrosoftSubmit = async (e?: React.FormEvent) => {
    e?.preventDefault();
    setError(null);
    saveMicrosoftConfig({ clientId, tenantId });
    setConnecting('ms');
    try {
      await onLoginMicrosoft(clientId.trim(), tenantId.trim() || 'common');
      onClose();
    } catch (err) {
      setShowConfig(true);
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  const handleLocalConnect = async () => {
    setError(null);
    setConnecting('local');
    try {
      await onLoginLocalOutlook();
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConnecting(null);
    }
  };

  const handleDemoConnect = async () => {
    setError(null);
    setConnecting('demo');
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
      <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        {/* Header */}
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

        {/* Body */}
        <div className="flex-1 space-y-4 overflow-y-auto px-6 py-5">
          {error && (
            <div className="rounded-xl border border-red-200 bg-red-50 p-3.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
              {error}
            </div>
          )}

          {/* Option 1: Microsoft 365 / Outlook Graph OAuth */}
          <form
            onSubmit={handleMicrosoftSubmit}
            className="rounded-2xl border border-[#0078d4]/35 bg-[#0078d4]/[0.03] p-5 dark:border-[#4cc2ff]/35 dark:bg-[#4cc2ff]/[0.04]"
          >
            <div className="flex flex-wrap items-start justify-between gap-2">
              <div className="flex items-start gap-3">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#0078d4] text-white">
                  <CloudUpload className="h-5 w-5" />
                </div>
                <div>
                  <div className="flex flex-wrap items-center gap-2">
                    <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                      {t.msCardTitle}
                    </h4>
                    <span className="rounded-full bg-[#0078d4]/15 px-2 py-0.5 text-[10px] font-semibold text-[#0078d4] dark:bg-[#4cc2ff]/20 dark:text-[#4cc2ff]">
                      {t.msCardBadge}
                    </span>
                  </div>
                  <p className="mt-1 text-xs text-slate-600 dark:text-slate-400">{t.msCardDesc}</p>
                </div>
              </div>
            </div>

            {showConfig && (
              <div className="mt-4 space-y-3 rounded-xl border border-slate-200/90 bg-white p-3.5 dark:border-slate-700 dark:bg-slate-900/70">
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
                      className="w-full rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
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
                      className="w-full rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg bg-slate-50 px-2.5 py-1.5 text-[11px] text-slate-600 dark:bg-slate-800/80 dark:text-slate-300">
                  <div className="min-w-0 flex-1 truncate">
                    <span className="font-medium">{t.redirectLabel} </span>
                    <code className="font-mono text-[#0078d4] dark:text-[#4cc2ff]">
                      {REDIRECT_URI}
                    </code>
                  </div>
                  <button
                    type="button"
                    onClick={handleCopyRedirect}
                    className="inline-flex shrink-0 items-center gap-1 rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                  >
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

            <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
              <button
                type="submit"
                disabled={connecting !== null}
                className="inline-flex items-center gap-2 rounded-xl bg-[#0078d4] px-4 py-2 text-xs font-semibold text-white shadow-sm hover:bg-[#106ebe] disabled:opacity-50 dark:bg-[#4cc2ff] dark:text-slate-950"
              >
                {connecting === 'ms' ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <CloudUpload className="h-3.5 w-3.5" />
                )}
                {connecting === 'ms' ? t.msConnecting : t.msLoginBtn}
              </button>

              <button
                type="button"
                onClick={() => setShowConfig((v) => !v)}
                className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-[#0078d4] dark:text-slate-300 dark:hover:text-[#4cc2ff]"
              >
                <Settings2 className="h-3.5 w-3.5" />
                {showConfig ? t.configToggleHide : t.configToggleShow}
              </button>
            </div>
          </form>

          {/* Option 2: Local Windows Outlook (Classic COM) */}
          <div className="rounded-2xl border border-slate-200 bg-white p-5 dark:border-slate-700 dark:bg-slate-900/40">
            <div className="flex items-start gap-3">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-emerald-600 text-white">
                <Laptop className="h-5 w-5" />
              </div>
              <div className="flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                    {t.localCardTitle}
                  </h4>
                  <span className="rounded-full bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                    {t.localCardBadge}
                  </span>
                </div>
                <p className="mt-1 text-xs text-slate-600 dark:text-slate-400">
                  {t.localCardDesc}
                </p>
                {!isWindowsDesktop && (
                  <p className="mt-2 text-[11px] text-amber-700 dark:text-amber-300">
                    {t.localWindowsOnly}
                  </p>
                )}
                <div className="mt-3">
                  <button
                    type="button"
                    disabled={connecting !== null || !isWindowsDesktop}
                    onClick={handleLocalConnect}
                    className="inline-flex items-center gap-2 rounded-xl border border-emerald-600 bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-45"
                  >
                    {connecting === 'local' ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Laptop className="h-3.5 w-3.5" />
                    )}
                    {connecting === 'local' ? t.localConnecting : t.localBtn}
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* Option 3: Demo Mode */}
          <div className="rounded-2xl border border-slate-200 bg-slate-50/70 p-4 dark:border-slate-800 dark:bg-slate-900/20">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <Sparkles className="mt-0.5 h-4 w-4 shrink-0 text-[#0078d4] dark:text-[#4cc2ff]" />
                <div>
                  <h4 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    {t.demoCardTitle}
                  </h4>
                  <p className="text-[11px] text-slate-500 dark:text-slate-400">
                    {t.demoCardDesc}
                  </p>
                </div>
              </div>
              <button
                type="button"
                disabled={connecting !== null}
                onClick={handleDemoConnect}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                {connecting === 'demo' && <Loader2 className="h-3 w-3 animate-spin" />}
                {t.demoBtn}
              </button>
            </div>
          </div>
        </div>

        {/* Footer */}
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
