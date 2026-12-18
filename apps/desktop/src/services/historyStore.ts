/**
 * @file historyStore.ts
 * @description Persistenter Speicher-Service für den Import- und Undo-Verlauf (`ImportHistoryEntry`).
 * Speichert abgeschlossene Outlook-Synchronisationen inklusive Rückgängig-Snapshots und vCard-Backups
 * primär über die Electron-IPC-Brücke (`window.kontaktDesktop`, gespeichert in `electron/main.ts`)
 * und fällt im reinen Webbrowser automatisch auf `localStorage` zurück.
 * Wird von `App.tsx` beim Start geladen und nach Syncs sowie Undo-Vorgängen aktualisiert.
 */

import type { ImportHistoryEntry } from '@kontakt-import/shared';

/** Schlüssel für die Browser-Fallback-Speicherung im `localStorage`. */
const STORAGE_KEY = 'kontakt_import_history_v1';

/**
 * Lädt alle protokollierten Import-Einträge aus dem Desktop-Speicher oder alternativ aus `localStorage`.
 * @returns Chronologische Liste gespeicherter Verlaufseinträge (bei Fehlern leeres Array).
 */
export async function loadImportHistory(): Promise<ImportHistoryEntry[]> {
  // In der Electron-App bevorzugt die dateibasierte Persistenz im Main-Prozess abfragen
  if (window.kontaktDesktop?.loadHistory) {
    // IPC-Aufruf absichern, damit ein Dateisystemfehler nicht die UI blockiert
    try {
      return await window.kontaktDesktop.loadHistory();
    } catch {
      // Bei IPC-Fehler still auf den Browser-Speicher (`localStorage`) ausweichen
    }
  }
  // Fallback für Web-Preview oder fehlgeschlagenen IPC-Zugriff: JSON sicher aus `localStorage` lesen
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    // Wenn noch kein Verlauf angelegt wurde, sofort leere Liste zurückgeben
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    // Vor Rückgabe sicherstellen, dass es sich tatsächlich um ein Array handelt
    return Array.isArray(parsed) ? (parsed as ImportHistoryEntry[]) : [];
  } catch {
    return [];
  }
}

/**
 * Speichert den aktualisierten Import-Verlauf (maximal die jüngsten 30 Einträge) dauerhaft ab.
 * Die Begrenzung auf 30 Einträge schützt vor unbegrenztem Wachstum durch eingebettete vCard-Backups.
 * @param entries Vollständige Liste der zu sichernden Verlaufseinträge.
 */
export async function saveImportHistory(entries: ImportHistoryEntry[]): Promise<void> {
  // Liste auf die neuesten 30 Läufe begrenzen, damit Speicherbedarf und Backup-Größe kontrollierbar bleiben
  const trimmed = entries.slice(0, 30);
  // In Electron über die Preload-Brücke ins Benutzerdaten-Verzeichnis schreiben
  if (window.kontaktDesktop?.saveHistory) {
    // Fehler beim Schreiben auf Festplatte abfangen und ggf. in `localStorage` puffern
    try {
      await window.kontaktDesktop.saveHistory(trimmed);
      return;
    } catch {
      // Bei IPC-Fehler auf `localStorage` zurückfallen
    }
  }
  // Browser-Fallback: Verlauf serialisieren und Speicher-Quota-Fehler stillschweigend ignorieren
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // Quota-Überschreitungen im Browser sollen laufende Importe nicht abbrechen
  }
}
