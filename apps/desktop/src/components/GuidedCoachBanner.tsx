/**
 * @file GuidedCoachBanner.tsx
 * @description Interaktiver Schritt-Begleiter (Coach-Banner) für den standardmäßig aktiven
 * „Geführten Modus“ (optimiert für Technikanfänger und Senioren nach UX-psychologischen Prinzipien).
 *
 * Psychologische Grundlagen:
 * - Goal-Gradient-Effekt: Klar sichtbarer 3-Schritt-Fortschrittsbalken motiviert zum Abschluss.
 * - Cognitive Load Theory: Reduziert die aktuelle Aufgabe auf genau eine kurze, verständliche Anweisung.
 * - Psychologische Sicherheit (Don Norman): Beruhigt den Nutzer („Nichts geht kaputt, 1-Klick-Rückgängig“).
 *
 * Modul-Zusammenhänge:
 * - Wird von `App.tsx` oberhalb von `UploadStep`, `ReviewStep` und `SaveStep` gerendert,
 *   sobald `guidedMode === true` aktiv ist.
 */

import { CheckCircle2, Compass, ShieldCheck } from 'lucide-react';
import type { Language } from '../i18n';
import type { WizardStep } from './Header';

/** Eingabe-Props für das `GuidedCoachBanner`. */
interface GuidedCoachBannerProps {
  /** Aktueller Assistentenschritt (`1` = Datei wählen, `2` = Prüfen, `3` = Speichern). */
  step: WizardStep;
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Anzahl vorgemerkter Dateien in der Warteschlange (steuert den dynamischen Hinweistext in Schritt 1). */
  queuedCount: number;
  /** Anzahl bereits erkannter Kontakte. */
  contactCount: number;
  /** Kennzeichnet, ob der Nutzer bereits dauerhaft mit Outlook/E-Mail verbunden ist. */
  isConnected: boolean;
  /** Name des verbundenen Kontos (falls angemeldet). */
  connectedLabel?: string;
}

/**
 * Freundlicher Schritt-Begleiter mit visuellem Fortschrittsbalken, Alltagssprache-Anleitung
 * und beruhigendem Sicherheitshinweis.
 * @param props Aktueller Wizard-Status und Kontoverbindung aus `App.tsx`.
 * @returns Gut lesbares, kontrastreiches Coach-Banner.
 */
export function GuidedCoachBanner({
  step,
  language,
  queuedCount,
  contactCount,
  isConnected,
  connectedLabel,
}: GuidedCoachBannerProps) {
  const isDe = language === 'de';

  // Dynamische, kontextbezogene Anleitung in Alltagssprache für den exakt nächsten Klick bestimmen
  let headline = '';
  let hint = '';

  // Schritt 1 unterscheidet zwischen leerer Warteschlange und bereits gewählten Dateien
  if (step === 1) {
    if (queuedCount > 0) {
      headline = isDe
        ? `Super! ${queuedCount} ${queuedCount === 1 ? 'Datei ist' : 'Dateien sind'} bereit.`
        : `Great! ${queuedCount} ${queuedCount === 1 ? 'file is' : 'files are'} ready.`;
      hint = isDe
        ? 'Klicke jetzt unten auf den großen grünen Knopf „Kontakte einlesen“.'
        : 'Now click the big green "Read contacts" button below.';
    } else if (contactCount > 0) {
      headline = isDe
        ? `Es sind bereits ${contactCount} Kontakte geladen.`
        : `${contactCount} contacts are already loaded.`;
      hint = isDe
        ? 'Du kannst noch weitere Dateien hinzufügen oder direkt auf „Weiter zu Schritt 2“ klicken.'
        : 'You can add more files or click "Continue to Step 2".';
    } else {
      headline = isDe
        ? 'Schritt 1 von 3: Wähle deine Kontakt-Datei aus'
        : 'Step 1 of 3: Choose your contact file';
      hint = isDe
        ? 'Klicke einfach auf den großen blauen Knopf „Datei vom PC auswählen“ (Excel, CSV, Access, Word, PDF oder Foto) — den Rest erledigen wir automatisch.'
        : 'Just click the big blue "Choose file from PC" button — we handle the rest automatically.';
    }
  } else if (step === 2) {
    headline = isDe
      ? `Schritt 2 von 3: Wir haben ${contactCount} Kontakte für dich sortiert`
      : `Step 2 of 3: We organized ${contactCount} contacts for you`;
    hint = isDe
      ? 'Schau kurz drüber, ob Namen, E-Mail-Adressen und Telefonnummern stimmen. Klicke danach auf den großen blauen Knopf „Weiter zum Speichern“.'
      : 'Take a quick look at names, emails, and phone numbers. Then click the big blue "Continue to Save" button.';
  } else {
    // Schritt 3 unterscheidet zwischen noch nicht verbundenem und bereits angemeldetem Outlook-Konto
    if (!isConnected) {
      headline = isDe
        ? 'Schritt 3 von 3: Einmal mit Outlook verbinden & speichern'
        : 'Step 3 of 3: Connect Outlook once & save';
      hint = isDe
        ? 'Klicke auf „Mit Outlook verbinden“. Einmal angemeldet bleibst du dauerhaft eingeloggt — auch wenn du das Programm schließt.'
        : 'Click "Connect Outlook". Once signed in, you stay signed in — even after closing the app.';
    } else {
      headline = isDe
        ? `Schritt 3 von 3: Alles bereit zum Speichern (${contactCount} Kontakte)`
        : `Step 3 of 3: Ready to save (${contactCount} contacts)`;
      hint = isDe
        ? `Verbunden mit ${connectedLabel || 'Outlook'}. Klicke jetzt einfach auf den großen grünen Knopf „Alle Kontakte in Outlook speichern“.`
        : `Connected to ${connectedLabel || 'Outlook'}. Simply click the big green "Save all contacts to Outlook" button.`;
    }
  }

  // Drei nummerierte Meilensteine für den Goal-Gradient-Fortschrittsbalken
  const milestones: Array<{ num: WizardStep; title: string }> = [
    { num: 1, title: isDe ? '1. Datei wählen' : '1. Choose file' },
    { num: 2, title: isDe ? '2. Kurz prüfen' : '2. Quick check' },
    { num: 3, title: isDe ? '3. In Outlook speichern' : '3. Save to Outlook' },
  ];

  return (
    <section
      aria-label={isDe ? 'Geführte Schritt-für-Schritt-Hilfe' : 'Guided step-by-step assistant'}
      className="mx-auto mb-6 max-w-5xl rounded-2xl border-2 border-[#0078d4]/25 bg-gradient-to-r from-[#f0f7ff] via-white to-[#f0fdf4] p-5 shadow-xs dark:border-[#4cc2ff]/30 dark:from-[#162231] dark:via-[#1e222a] dark:to-[#13261d]"
    >
      {/* Visueller 3-Schritt-Fortschritt (Goal-Gradient-Effekt) */}
      <div className="mb-4 grid grid-cols-3 gap-2">
        {/* Jeden der drei Schritte als klare Fortschrittskachel darstellen */}
        {milestones.map((m) => {
          const done = step > m.num;
          const active = step === m.num;
          return (
            <div
              key={m.num}
              className={`flex items-center gap-2 rounded-xl px-3 py-2 text-sm font-semibold transition-all ${
                active
                  ? 'bg-[#0078d4] text-white shadow-xs dark:bg-[#4cc2ff] dark:text-slate-950'
                  : done
                    ? 'bg-emerald-100 text-emerald-900 dark:bg-emerald-950/70 dark:text-emerald-200'
                    : 'bg-slate-100 text-slate-500 dark:bg-slate-800/80 dark:text-slate-400'
              }`}
            >
              {/* Erledigte Schritte mit grünem Häkchen, aktuellen/künftigen mit klarer Ziffer markieren */}
              {done ? (
                <CheckCircle2 className="h-4 w-4 shrink-0" />
              ) : (
                <span
                  className={`flex h-5 w-5 shrink-0 items-center justify-center rounded-full text-xs font-bold ${
                    active
                      ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                      : 'bg-slate-200 text-slate-600 dark:bg-slate-700 dark:text-slate-300'
                  }`}
                >
                  {m.num}
                </span>
              )}
              <span className="truncate">{m.title}</span>
            </div>
          );
        })}
      </div>

      {/* Hauptanweisung in großer, kontrastreicher Alltagssprache */}
      <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
        <div className="flex items-start gap-3.5">
          <div className="mt-0.5 flex h-11 w-11 shrink-0 items-center justify-center rounded-2xl bg-[#0078d4]/15 text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
            <Compass className="h-6 w-6" />
          </div>
          <div>
            <h2 className="text-lg font-bold leading-snug text-slate-900 dark:text-white">
              {headline}
            </h2>
            <p className="mt-1 text-base leading-relaxed text-slate-700 dark:text-slate-200">
              {hint}
            </p>
          </div>
        </div>

        {/* Beruhigender Sicherheitshinweis (Error Prevention & Psychological Safety) */}
        <div className="inline-flex shrink-0 items-center gap-2 self-start rounded-xl border border-emerald-200 bg-emerald-50/90 px-3.5 py-2 text-xs font-medium text-emerald-900 sm:self-center dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-200">
          <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
          <span>
            {isDe
              ? 'Sicher: Originaldatei bleibt unverändert & 1-Klick-Rückgängig'
              : 'Safe: Original file untouched & 1-click undo'}
          </span>
        </div>
      </div>
    </section>
  );
}
