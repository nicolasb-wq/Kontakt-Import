import type { ImportHistoryEntry } from '@kontakt-import/shared';

const STORAGE_KEY = 'kontakt_import_history_v1';

export async function loadImportHistory(): Promise<ImportHistoryEntry[]> {
  if (window.kontaktDesktop?.loadHistory) {
    try {
      return await window.kontaktDesktop.loadHistory();
    } catch {
      // Fallback
    }
  }
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as ImportHistoryEntry[]) : [];
  } catch {
    return [];
  }
}

export async function saveImportHistory(entries: ImportHistoryEntry[]): Promise<void> {
  const trimmed = entries.slice(0, 30);
  if (window.kontaktDesktop?.saveHistory) {
    try {
      await window.kontaktDesktop.saveHistory(trimmed);
      return;
    } catch {
      // Fallback
    }
  }
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(trimmed));
  } catch {
    // ignore quota errors
  }
}
