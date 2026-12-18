import { useEffect, useMemo, useState } from 'react';
import {
  BookUser,
  Check,
  CheckCircle2,
  ChevronDown,
  CloudUpload,
  Download,
  FileSpreadsheet,
  GitMerge,
  Globe,
  Lock,
  Monitor,
  Moon,
  QrCode,
  RotateCcw,
  ShieldCheck,
  Sparkles,
  Sun,
} from 'lucide-react';

type Lang = 'de' | 'en';
type OS = 'windows' | 'mac';

const DOWNLOAD_URLS = {
  windows:
    import.meta.env.VITE_DOWNLOAD_WIN_URL || '/downloads/Kontakt-Import-Setup-1.0.0.exe',
  macPkg:
    import.meta.env.VITE_DOWNLOAD_MAC_PKG_URL || '/downloads/Kontakt-Import-1.0.0.pkg',
  macDmg:
    import.meta.env.VITE_DOWNLOAD_MAC_DMG_URL || '/downloads/Kontakt-Import-1.0.0.dmg',
};

const COPY = {
  de: {
    badge: '1-Klick Outlook Kontakt-Importer für Windows & macOS',
    heroTitle: 'Jede Kontaktdatei in einem Klick direkt in Outlook speichern.',
    heroSub:
      'Excel, CSV, vCard, Thunderbird LDIF, PDF, Word, E-Mail-Signaturen oder Visitenkarten-QR-Codes reinziehen – sauber sortieren, zusammenführen und ohne Outlook-Import-Assistent speichern.',
    winCta: 'Für Windows herunterladen (.exe)',
    macPkgCta: 'Für macOS herunterladen (1-Klick .pkg)',
    macDmgCta: 'macOS Disk-Image (.dmg)',
    installPromise:
      'Nur 1 Setup-Fenster (Desktop-Button Ja / Nein) · Kein Terminal · Startet danach automatisch',
    switchOsWin: 'Auch für Windows (.exe) verfügbar',
    switchOsMac: 'Auch für macOS (.pkg / .dmg) verfügbar',
    installTitle: 'So einfach funktioniert Download & Installation',
    installSteps: [
      {
        num: '1',
        title: 'Auf Download klicken',
        desc: 'Ein einziger Klick lädt das schlanke Setup direkt herunter – kein Konto, keine Bezahlschranke.',
      },
      {
        num: '2',
        title: 'Eine einzige Frage (Ja / Nein)',
        desc: 'Das Setup fragt nur, ob ein Desktop-Button erstellt werden soll – alles andere läuft unsichtbar im Hintergrund ohne Admin-Zwang oder Terminal.',
      },
      {
        num: '3',
        title: 'App startet automatisch',
        desc: 'Direkt nach der Installation öffnet sich Kontakt-Import von selbst. Dateien reinziehen, prüfen und auf „Speichern“ klicken.',
      },
    ],
    workflowTitle: 'In 3 Schritten zum sauberen Outlook-Adressbuch',
    workflowSteps: [
      {
        step: 'Schritt 1',
        title: 'Beliebige Dateien oder Ordner ablegen',
        desc: 'Excel, CSV (inkl. automatischer Umlaut-Reparatur), vCard, LDIF, PDF, Word, QR-Codes oder kopierte E-Mail-Signaturen.',
      },
      {
        step: 'Schritt 2',
        title: 'Automatisch sortieren, prüfen & mergen',
        desc: 'Interaktives Spalten-Mapping, Duplikat-Abgleich gegen Outlook mit Feld-für-Feld Smart-Merge und Outlook-Karten-Vorschau.',
      },
      {
        step: 'Schritt 3',
        title: '1-Klick in Outlook speichern (inkl. Undo)',
        desc: 'Direkt ins Microsoft-Konto in den Wunschordner mit Kategorien – plus automatisches Backup, 1-Klick-Undo und E-Mail-/vCard-Fallback.',
      },
    ],
    featuresTitle: 'Warum Kontakt-Import 20 klassische Tools ersetzt',
    features: [
      {
        icon: FileSpreadsheet,
        title: 'Alle Dateiformate & Spalten-Mapping',
        desc: 'Excel-Blatt-Auswahl, CSV ohne Kopfzeile, automatische Windows-1252-Umlaut-Reparatur und speicherbare Vorlagen.',
      },
      {
        icon: Lock,
        title: '100 % offline für Dokumente & Tabellen',
        desc: 'Excel, CSV, vCard, LDIF, PDF, Word und QR-Codes werden komplett lokal auf deinem Gerät ausgelesen.',
      },
      {
        icon: GitMerge,
        title: 'Smart-Merge statt Überschreiben',
        desc: 'Bestehende Outlook-Kontakte bleiben erhalten – fehlende Nummern, Adressen oder Positionen werden intelligent ergänzt.',
      },
      {
        icon: RotateCcw,
        title: 'Automatisches Backup & 1-Klick-Undo',
        desc: 'Vor jeder Synchronisierung wird ein lokales Backup erstellt. Änderungen lassen sich jederzeit mit einem Klick rückgängig machen.',
      },
      {
        icon: QrCode,
        title: 'QR-Codes & Postfach-Signaturen',
        desc: 'Liest vCard/MECARD-QR-Codes lokal aus Bildern und findet optional Kontakte in deinen letzten Outlook-E-Mails.',
      },
      {
        icon: CloudUpload,
        title: 'Kein Outlook-Import-Menü nötig',
        desc: 'Speichert per Microsoft Graph API direkt in Neues Outlook, Outlook Web, Desktop & Smartphone – oder sendet per E-Mail.',
      },
    ],
    privacyTitle: 'DSGVO & Datenschutz ab Werk',
    privacyPoints: [
      'Tabellen (Excel/CSV), vCard, LDIF, PDF, Word und QR-Codes verlassen deinen Computer niemals.',
      'Keine eigene Kontakt-Cloud und kein Abo-Konto erforderlich.',
      'Lokale Sicherungskopien & vollständiger Outlook-Adressbuch-Export jederzeit verfügbar.',
    ],
    faqTitle: 'Häufige Fragen',
    faqs: [
      {
        q: 'Funktioniert das sowohl mit dem „Neuen Outlook“ als auch mit Outlook Classic & Mac?',
        a: 'Ja! Durch die direkte Microsoft-Graph-Anbindung landen alle Kontakte sofort in deinem Microsoft-365- / Outlook.com-Konto und erscheinen im Neuen Outlook, Outlook Web, Classic Outlook und auf deinem Smartphone.',
      },
      {
        q: 'Öffnet sich beim Installieren oder Starten ein Terminal-Fenster?',
        a: 'Nein. Die komplette lokale Verarbeitungs-Engine (Excel, CSV, vCard, LDIF, PDF, Word, QR) ist unsichtbar in der Desktop-App integriert.',
      },
      {
        q: 'Was passiert bei einer Windows-SmartScreen- oder macOS-Hinweismeldung?',
        a: 'Solange der Installer noch nicht mit einem kostenpflichtigen Unternehmenszertifikat signiert wurde, kann Windows/macOS beim ersten Start einmalig nachfragen („Trotzdem ausführen“ bzw. „Dennoch öffnen“). Code-Signing-Hooks für Azure Trusted Signing & Apple Notarization sind bereits im Projekt vorbereitet.',
      },
    ],
    footer: 'Kontakt-Import · Entwickelt für schnelles, sicheres Outlook-Kontaktmanagement',
  },
  en: {
    badge: '1-Click Outlook Contact Importer for Windows & macOS',
    heroTitle: 'Save any contact file straight into Outlook in one click.',
    heroSub:
      'Drop Excel, CSV, vCard, Thunderbird LDIF, PDF, Word, email signatures, or business card QR codes — clean, smart-merge, and save directly without Outlook’s import wizard.',
    winCta: 'Download for Windows (.exe)',
    macPkgCta: 'Download for macOS (1-Click .pkg)',
    macDmgCta: 'macOS Disk Image (.dmg)',
    installPromise:
      'Single setup prompt (Desktop shortcut Yes / No) · No terminal · Auto-launches after install',
    switchOsWin: 'Also available for Windows (.exe)',
    switchOsMac: 'Also available for macOS (.pkg / .dmg)',
    installTitle: 'Zero-friction download & installation',
    installSteps: [
      {
        num: '1',
        title: 'Click Download once',
        desc: 'A single click downloads the lightweight installer — no account signup, no paywall.',
      },
      {
        num: '2',
        title: 'One simple Yes / No question',
        desc: 'Setup only asks whether to create a Desktop shortcut — everything else runs silently without admin prompts or terminal windows.',
      },
      {
        num: '3',
        title: 'Launches automatically',
        desc: 'As soon as installation finishes, Kontakt-Import opens on its own. Drop your files, review, and click Save.',
      },
    ],
    workflowTitle: '3 steps to a clean Outlook address book',
    workflowSteps: [
      {
        step: 'Step 1',
        title: 'Drop any files or folders',
        desc: 'Excel, CSV (with automatic encoding & umlaut repair), vCard, LDIF, PDF, Word, QR codes, or pasted email signatures.',
      },
      {
        step: 'Step 2',
        title: 'Sort, clean & smart-merge',
        desc: 'Interactive column mapper, Outlook duplicate detection with field-by-field Smart-Merge preview, and visual Outlook cards.',
      },
      {
        step: 'Step 3',
        title: '1-Click Save to Outlook (with Undo)',
        desc: 'Sync straight to any Outlook folder & category — backed up automatically with 1-Click Undo plus email/vCard/Excel/PDF exports.',
      },
    ],
    featuresTitle: 'Built to outperform legacy converters',
    features: [
      {
        icon: FileSpreadsheet,
        title: 'Any format & interactive mapping',
        desc: 'Excel worksheet selector, headerless CSV support, automatic Windows-1252 umlaut repair, and reusable mapping presets.',
      },
      {
        icon: Lock,
        title: '100% offline for docs & spreadsheets',
        desc: 'Excel, CSV, vCard, LDIF, PDF, Word, and QR codes are processed completely locally on your computer.',
      },
      {
        icon: GitMerge,
        title: 'Smart-Merge instead of overwriting',
        desc: 'Existing Outlook details are preserved — only missing numbers, job titles, or notes are intelligently added.',
      },
      {
        icon: RotateCcw,
        title: 'Auto-Backup & 1-Click Undo',
        desc: 'Every sync creates a local safety snapshot. Revert created or updated contacts in Outlook with a single click.',
      },
      {
        icon: QrCode,
        title: 'QR codes & Outlook inbox scan',
        desc: 'Reads vCard/MECARD QR codes offline from images and optionally extracts signatures from recent Outlook emails.',
      },
      {
        icon: CloudUpload,
        title: 'Skip the Outlook import wizard',
        desc: 'Writes directly via Microsoft Graph API to New Outlook, Outlook Web, Desktop & mobile — or emails a vCard fallback.',
      },
    ],
    privacyTitle: 'GDPR & Privacy by Design',
    privacyPoints: [
      'Spreadsheets, vCards, LDIF, PDFs, Word docs, and QR codes never leave your device.',
      'No third-party contact cloud and no mandatory account.',
      'Full Outlook address book backups (.vcf / .xlsx / .csv) anytime.',
    ],
    faqTitle: 'Frequently asked questions',
    faqs: [
      {
        q: 'Does this work with New Outlook, Classic Outlook, and Outlook on Mac?',
        a: 'Yes! Using the official Microsoft Graph API, contacts sync straight to your Microsoft 365 / Outlook.com account and appear across New Outlook, Web, Classic Desktop, and mobile.',
      },
      {
        q: 'Will any terminal or command window open?',
        a: 'Never. All local parsing (Excel, CSV, vCard, LDIF, PDF, Word, QR) runs invisibly inside the desktop app.',
      },
      {
        q: 'What about Windows SmartScreen or macOS Gatekeeper?',
        a: 'Until signed with an organization code-signing certificate, Windows/macOS may show a first-run prompt ("Run anyway" / "Open anyway"). Azure Trusted Signing & Apple Notarization hooks are built right in.',
      },
    ],
    footer: 'Kontakt-Import · Fast, private Outlook contact management',
  },
} as const;

export function App() {
  const [lang, setLang] = useState<Lang>('de');
  const [dark, setDark] = useState(false);
  const [os, setOs] = useState<OS>('windows');
  const [openFaq, setOpenFaq] = useState<number | null>(0);
  const [downloadFeedback, setDownloadFeedback] = useState<string | null>(null);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', dark);
  }, [dark]);

  useEffect(() => {
    const ua = navigator.userAgent.toLowerCase();
    if (ua.includes('mac')) setOs('mac');
    else setOs('windows');
  }, []);

  const t = COPY[lang];

  const primaryLabel = useMemo(
    () => (os === 'windows' ? t.winCta : t.macPkgCta),
    [os, t],
  );
  const primaryUrl = os === 'windows' ? DOWNLOAD_URLS.windows : DOWNLOAD_URLS.macPkg;

  const handleDownloadClick = (label: string) => {
    setDownloadFeedback(
      lang === 'de'
        ? `Download gestartet: ${label}. Öffne anschließend einfach die heruntergeladene Datei – alles Weitere läuft automatisch.`
        : `Download started: ${label}. Open the downloaded file to install with one prompt.`,
    );
  };

  return (
    <div className="min-h-screen bg-[#f5f7fa] text-slate-900 transition-colors dark:bg-[#14171c] dark:text-slate-100">
      {/* Header */}
      <header className="sticky top-0 z-20 border-b border-slate-200/80 bg-white/85 backdrop-blur-md dark:border-slate-800 dark:bg-[#1e222a]/85">
        <div className="mx-auto flex max-w-6xl items-center justify-between px-6 py-3.5">
          <div className="flex items-center gap-3">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-[#0078d4] text-white shadow-sm">
              <BookUser className="h-5 w-5" />
            </div>
            <span className="text-base font-semibold">Kontakt-Import</span>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setLang((l) => (l === 'de' ? 'en' : 'de'))}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              <Globe className="h-3.5 w-3.5" />
              {lang.toUpperCase()}
            </button>
            <button
              type="button"
              onClick={() => setDark((d) => !d)}
              className="rounded-lg border border-slate-200 bg-white p-1.5 text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              {dark ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
            </button>
          </div>
        </div>
      </header>

      {/* Hero */}
      <section className="mx-auto max-w-5xl px-6 pt-16 pb-14 text-center">
        <span className="inline-flex items-center gap-1.5 rounded-full border border-[#0078d4]/25 bg-[#0078d4]/10 px-3.5 py-1 text-xs font-semibold text-[#0078d4] dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10 dark:text-[#4cc2ff]">
          <Sparkles className="h-3.5 w-3.5" />
          {t.badge}
        </span>

        <h1 className="mx-auto mt-5 max-w-3xl text-4xl font-bold tracking-tight text-slate-900 sm:text-5xl dark:text-white">
          {t.heroTitle}
        </h1>
        <p className="mx-auto mt-4 max-w-2xl text-base leading-relaxed text-slate-600 dark:text-slate-300">
          {t.heroSub}
        </p>

        {/* Download CTA */}
        <div className="mt-8 flex flex-col items-center gap-3">
          <div className="flex flex-wrap justify-center gap-3">
            <a
              href={primaryUrl}
              download
              onClick={() => handleDownloadClick(primaryLabel)}
              className="inline-flex items-center gap-2.5 rounded-2xl bg-[#0078d4] px-7 py-4 text-base font-semibold text-white shadow-lg shadow-[#0078d4]/25 transition-transform hover:-translate-y-0.5 hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
            >
              <Download className="h-5 w-5" />
              {primaryLabel}
            </a>

            {os === 'mac' && (
              <a
                href={DOWNLOAD_URLS.macDmg}
                download
                onClick={() => handleDownloadClick(t.macDmgCta)}
                className="inline-flex items-center gap-2 rounded-2xl border border-slate-200 bg-white px-5 py-4 text-sm font-semibold text-slate-800 shadow-xs hover:bg-slate-50 dark:border-slate-700 dark:bg-[#1e222a] dark:text-slate-100"
              >
                <Download className="h-4 w-4" />
                {t.macDmgCta}
              </a>
            )}
          </div>

          <p className="flex items-center gap-1.5 text-xs font-medium text-emerald-700 dark:text-emerald-400">
            <CheckCircle2 className="h-4 w-4 shrink-0" />
            {t.installPromise}
          </p>

          <button
            type="button"
            onClick={() => setOs((prev) => (prev === 'windows' ? 'mac' : 'windows'))}
            className="mt-1 inline-flex items-center gap-1.5 text-xs font-medium text-slate-500 underline-offset-4 hover:text-[#0078d4] hover:underline dark:text-slate-400"
          >
            <Monitor className="h-3.5 w-3.5" />
            {os === 'windows' ? t.switchOsMac : t.switchOsWin}
          </button>

          {downloadFeedback && (
            <div className="mt-3 max-w-xl rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-xs font-medium text-emerald-900 dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-200">
              {downloadFeedback}
            </div>
          )}
        </div>
      </section>

      {/* Zero-Friction Installation Steps */}
      <section className="mx-auto max-w-6xl px-6 py-10">
        <h2 className="text-center text-2xl font-bold tracking-tight">{t.installTitle}</h2>
        <div className="mt-8 grid gap-5 md:grid-cols-3">
          {t.installSteps.map((s) => (
            <div
              key={s.num}
              className="rounded-2xl border border-slate-200 bg-white p-6 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
            >
              <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-[#0078d4] text-sm font-bold text-white dark:bg-[#4cc2ff] dark:text-slate-950">
                {s.num}
              </div>
              <h3 className="mt-4 text-base font-semibold">{s.title}</h3>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
                {s.desc}
              </p>
            </div>
          ))}
        </div>
      </section>

      {/* 3-Step Product Workflow */}
      <section className="mx-auto max-w-6xl px-6 py-10">
        <h2 className="text-center text-2xl font-bold tracking-tight">{t.workflowTitle}</h2>
        <div className="mt-8 grid gap-5 md:grid-cols-3">
          {t.workflowSteps.map((w) => (
            <div
              key={w.step}
              className="rounded-2xl border border-[#0078d4]/20 bg-gradient-to-b from-white to-slate-50/70 p-6 dark:border-[#4cc2ff]/20 dark:from-[#1e222a] dark:to-[#181b22]"
            >
              <span className="text-xs font-bold tracking-wider text-[#0078d4] uppercase dark:text-[#4cc2ff]">
                {w.step}
              </span>
              <h3 className="mt-2 text-base font-semibold">{w.title}</h3>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
                {w.desc}
              </p>
            </div>
          ))}
        </div>
      </section>

      {/* Feature Matrix */}
      <section className="mx-auto max-w-6xl px-6 py-10">
        <h2 className="text-center text-2xl font-bold tracking-tight">{t.featuresTitle}</h2>
        <div className="mt-8 grid gap-5 sm:grid-cols-2 lg:grid-cols-3">
          {t.features.map((f) => {
            const Icon = f.icon;
            return (
              <div
                key={f.title}
                className="rounded-2xl border border-slate-200 bg-white p-6 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
              >
                <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#0078d4]/10 text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
                  <Icon className="h-5 w-5" />
                </div>
                <h3 className="mt-4 text-base font-semibold">{f.title}</h3>
                <p className="mt-1.5 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
                  {f.desc}
                </p>
              </div>
            );
          })}
        </div>
      </section>

      {/* GDPR Trust Section */}
      <section className="mx-auto max-w-5xl px-6 py-10">
        <div className="rounded-3xl border border-emerald-200 bg-emerald-50/70 p-8 dark:border-emerald-900/60 dark:bg-emerald-950/30">
          <div className="flex items-center gap-3">
            <ShieldCheck className="h-7 w-7 text-emerald-600 dark:text-emerald-400" />
            <h2 className="text-xl font-bold">{t.privacyTitle}</h2>
          </div>
          <ul className="mt-4 space-y-2.5">
            {t.privacyPoints.map((pt) => (
              <li key={pt} className="flex items-start gap-2.5 text-sm text-slate-700 dark:text-slate-200">
                <Check className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
                <span>{pt}</span>
              </li>
            ))}
          </ul>
        </div>
      </section>

      {/* FAQ */}
      <section className="mx-auto max-w-4xl px-6 py-10">
        <h2 className="text-center text-2xl font-bold tracking-tight">{t.faqTitle}</h2>
        <div className="mt-6 space-y-3">
          {t.faqs.map((item, idx) => {
            const isOpen = openFaq === idx;
            return (
              <div
                key={item.q}
                className="overflow-hidden rounded-2xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-[#1e222a]"
              >
                <button
                  type="button"
                  onClick={() => setOpenFaq(isOpen ? null : idx)}
                  className="flex w-full items-center justify-between px-5 py-4 text-left text-sm font-semibold"
                >
                  <span>{item.q}</span>
                  <ChevronDown
                    className={`h-4 w-4 shrink-0 text-slate-400 transition-transform ${
                      isOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>
                {isOpen && (
                  <div className="border-t border-slate-100 px-5 py-3.5 text-sm leading-relaxed text-slate-600 dark:border-slate-800 dark:text-slate-300">
                    {item.a}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      </section>

      <footer className="border-t border-slate-200/80 py-8 text-center text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
        {t.footer}
      </footer>
    </div>
  );
}

export default App;
