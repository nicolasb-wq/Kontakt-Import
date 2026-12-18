/**
 * @file MergePreviewModal.tsx
 * @description Modaler Vorschaudialog zum Vergleichen eines neu importierten Kontakts mit einem
 * bereits vorhandenen Outlook-Bestandskontakt (Smart-Merge in Schritt 2).
 * Wichtigkeit: Macht vor dem eigentlichen Speichervorgang transparent sichtbar, welche Felder
 * ergänzt (`add`), aktualisiert (`update`) oder unverändert erhalten (`keep`) werden, um
 * versehentliches Überschreiben wichtiger Bestandsdaten zu verhindern.
 * Zusammenhänge: Wird aus `ReviewStep.tsx` (Tabellen-/Gruppenansicht und `ContactCardGrid.tsx`)
 * geöffnet, bezieht Texte aus `i18n.ts` und nutzt die Merge-Berechnung `mergeContactWithOutlook`
 * aus `@kontakt-import/shared`.
 */

import { GitMerge, X } from 'lucide-react';
import {
  mergeContactWithOutlook,
  type Contact,
  type OutlookExistingContact,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

/**
 * Eingabe-Props für das `MergePreviewModal`.
 * Übergibt den neu eingelesenen Kontakt, den erkannten Outlook-Treffer und die Schließ-Funktion.
 */
interface MergePreviewModalProps {
  /** Neu eingelesener Kontakt aus den Importquellen. */
  incoming: Contact;
  /** Zugehöriger bereits existierender Kontakt aus Outlook oder Demo-Bestand. */
  existing: OutlookExistingContact;
  /** Aktive Sprache der Benutzeroberfläche (`de` oder `en`). */
  language: Language;
  /** Callback zum Schließen des Vorschaufensters. */
  onClose: () => void;
}

/**
 * Zeigt eine feldweise Gegenüberstellung („Vorher“ vs. „Nachher“) der Smart-Merge-Logik an.
 * Berechnet die Abweichungen einmalig über `mergeContactWithOutlook` ohne Änderungen am Originalzustand.
 * @param props Enthält eingehenden Kontakt, Outlook-Bestandskontakt, Sprache und Close-Handler.
 * @returns Modales Overlay mit Feldvergleichstabelle.
 */
export function MergePreviewModal({
  incoming,
  existing,
  language,
  onClose,
}: MergePreviewModalProps) {
  // Übersetzungsblock für den Merge-Vorschau-Dialog laden
  const t = translations[language].mergeModal;
  // Feldweise Merge-Differenzen zwischen Bestandskontakt und Importkontakt berechnen
  const { diffs } = mergeContactWithOutlook(incoming, existing);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[85vh] w-full max-w-3xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div className="flex items-start gap-3">
            <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-blue-50 text-[#0078d4] dark:bg-blue-950/60 dark:text-[#4cc2ff]">
              <GitMerge className="h-5 w-5" />
            </div>
            <div>
              <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">
                {t.title} — {incoming.displayName}
              </h3>
              <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">{t.subtitle}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-4">
          <table className="w-full text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 text-slate-500 uppercase dark:border-slate-800 dark:text-slate-400">
                <th className="py-2 pr-3">{t.colField}</th>
                <th className="py-2 pr-3">{t.colBefore}</th>
                <th className="py-2 pr-3">{t.colAfter}</th>
                <th className="py-2 text-right">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {/* Durchläuft alle berechneten Feld-Differenzen und visualisiert Ergänzung, Änderung oder Beibehaltung */}
              {diffs.map((d) => (
                <tr key={d.field}>
                  <td className="py-2.5 pr-3 font-medium text-slate-800 dark:text-slate-200">
                    {d.label}
                  </td>
                  <td className="max-w-[200px] py-2.5 pr-3 whitespace-pre-wrap text-slate-500 dark:text-slate-400">
                    {d.before}
                  </td>
                  <td className="max-w-[220px] py-2.5 pr-3 whitespace-pre-wrap font-medium text-slate-900 dark:text-slate-100">
                    {d.after}
                  </td>
                  <td className="py-2.5 text-right">
                    <span
                      className={`inline-block rounded-full px-2 py-0.5 text-[11px] font-medium ${
                        d.action === 'add'
                          ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                          : d.action === 'update'
                            ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                            : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300'
                      }`}
                    >
                      {/* Wählt das passende Status-Label je nach erkannter Merge-Aktion */}
                      {d.action === 'add'
                        ? t.badgeAdd
                        : d.action === 'update'
                          ? t.badgeUpdate
                          : t.badgeKeep}
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="flex justify-end border-t border-slate-200 px-6 py-3.5 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="rounded-xl bg-[#0078d4] px-4 py-2 text-xs font-semibold text-white hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
          >
            {t.close}
          </button>
        </div>
      </div>
    </div>
  );
}
