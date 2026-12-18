/**
 * @file ColumnMappingModal.tsx
 * @description Modaler Dialog zur interaktiven Spaltenzuordnung, Vorlagenverwaltung und direkten
 * Inline-Tabellenbearbeitung für Excel-, Calc-, CSV/TSV- und Access-Datenbanken (`.accdb`/`.mdb`).
 * Unterstützt mehrblättrige Arbeitsmappen bzw. mehrere Access-Tabellen mit getrennt gespeicherten
 * Spaltenzuordnungen (`mappingsBySheet`) sowie Multi-Personen-Zeilen (z. B. Ansprechpartner 1/2).
 * Wichtigkeit: Verhindert Informationsverlust beim Blattwechsel und ermöglicht das Korrigieren
 * einzelner Zellen oder ganzer Kopfzeilen-Deutungen vor der Umwandlung in Kontakt-Objekte.
 * Zusammenhänge: Wird von `App.tsx` für jede eintragspflichtige Tabelle aus `pendingTables`
 * gerendert, nutzt Preset-Speicherfunktionen aus `services/fileProcessor.ts`, Tabellenparser
 * (`buildContactsFromTable`, `detectTablePersonGroups`, `suggestColumnMapping`, `generateId`)
 * aus `@kontakt-import/shared` sowie Übersetzungen aus `i18n.ts`.
 */

import { useEffect, useMemo, useState } from 'react';
import {
  BookmarkPlus,
  Check,
  CheckCircle2,
  Columns,
  Database,
  FileSpreadsheet,
  Plus,
  Search,
  Sparkles,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import {
  buildContactsFromTable,
  detectTablePersonGroups,
  generateId,
  suggestColumnMapping,
  type Contact,
  type MappableField,
  type MappingPreset,
  type TabularInspection,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import {
  deleteMappingPreset,
  loadMappingPresets,
  saveMappingPreset,
} from '../services/fileProcessor';

/**
 * Eingabe-Props für das `ColumnMappingModal`.
 * Übergibt die voranalysierten Tabellenblätter sowie Callbacks zum Abbrechen, Teilimport und Abschluss.
 */
interface ColumnMappingModalProps {
  /** Voranalysierte Tabellen-/Access-Inspektion inklusive Blättern, Rohtabellen und Spaltenvorschlägen. */
  inspection: TabularInspection;
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Standard-Landesvorwahl für lokale Telefonnummern ohne Länderpräfix. */
  defaultCountryCode?: string;
  /** Überspringt die aktuelle Datei und schließt den Dialog. */
  onCancel: () => void;
  /** Optionaler Callback für Multi-Sheet-Dateien: importiert das aktuelle Blatt, hält den Dialog aber offen. */
  onImportKeepOpen?: (contacts: Contact[], sourceLabel: string) => void;
  /** Importiert das aktuell ausgewählte Blatt final und schließt diesen Tabellendialog. */
  onConfirm: (contacts: Contact[], sourceLabel: string) => void;
}

/** Vollständige Auswahlliste aller unterstützten Zielfelder inklusive `ignore` für die Spaltenzuordnung. */
const ALL_FIELDS: MappableField[] = [
  'ignore',
  'title',
  'firstName',
  'middleName',
  'lastName',
  'nickName',
  'fullName',
  'company',
  'department',
  'jobTitle',
  'profession',
  'officeLocation',
  'spouseName',
  'email',
  'email2',
  'email3',
  'mobile',
  'businessPhone',
  'homePhone',
  'street',
  'postalCode',
  'city',
  'state',
  'country',
  'homeStreet',
  'homePostalCode',
  'homeCity',
  'homeState',
  'homeCountry',
  'website',
  'birthday',
  'notes',
  'categories',
  'photoUrl',
];

/** Maximale Zeilenanzahl im Inline-Dateneditor vor explizitem Aufklappen aller Zeilen (UI-Performance). */
const INITIAL_EDITOR_LIMIT = 200;

/**
 * Dialog zum Prüfen, Zuordnen und Bearbeiten mehrblättriger Tabellen- und Access-Daten.
 * @param props Inspektionsdaten, Sprache, optionale Landesvorwahl und Import-Callbacks aus `App.tsx`.
 * @returns Modales Mapping- und Inline-Editor-Fenster.
 */
export function ColumnMappingModal({
  inspection,
  language,
  defaultCountryCode,
  onCancel,
  onImportKeepOpen,
  onConfirm,
}: ColumnMappingModalProps) {
  // Lokalisierte Beschriftungen für Mapping-Tabelle, Editor und Feldnamen laden
  const t = translations[language].mapping;
  // Index des aktuell betrachteten Tabellenblatts bzw. der Access-Tabelle
  const [sheetIdx, setSheetIdx] = useState(0);
  // Aktiver Dialog-Tab: Spaltenzuordnung (`mapping`) oder Inline-Dateneditor (`editor`)
  const [activeTab, setActiveTab] = useState<'mapping' | 'editor'>('mapping');
  // Steuert, ob Zeile 0 als Spaltenüberschrift behandelt wird
  const [hasHeaderRow, setHasHeaderRow] = useState(true);
  // Editierbare Arbeitskopie aller Tabellenzeilen pro Blatt-Index
  const [rowsBySheet, setRowsBySheet] = useState<Record<number, string[][]>>(() => {
    const init: Record<number, string[][]> = {};
    // Zeilenkopien pro Tabellenblatt anlegen, damit Inline-Edits sauber getrennt bleiben
    inspection.sheets.forEach((s, idx) => {
      // Jede einzelne Zeile flach klonen, damit direkte Zell-Updates isoliert bleiben
      init[idx] = s.rows.map((r) => [...r]);
    });
    return init;
  });
  // Merkt bereits per „Importieren & nächstes Blatt“ übernommene Blatt-Indizes für grüne Häkchen
  const [importedSheets, setImportedSheets] = useState<Set<number>>(() => new Set());
  /** Mappings getrennt je Blatt-Index gespeichert, damit ein Blattwechsel manuelle Änderungen nicht löscht. */
  const [mappingsBySheet, setMappingsBySheet] = useState<
    Record<number, Record<number, MappableField>>
  >(() => {
    const init: Record<number, Record<number, MappableField>> = {};
    // Vorschläge aller Blätter beim Mounten initial hinterlegen
    inspection.sheets.forEach((s, idx) => {
      init[idx] = { ...(s.suggestedMapping ?? {}) };
    });
    return init;
  });
  // Persistierte Benutzer-Vorlagen für wiederkehrende Tabellenstrukturen
  const [presets, setPresets] = useState<MappingPreset[]>(() => loadMappingPresets());
  const [selectedPresetId, setSelectedPresetId] = useState('');
  const [newPresetName, setNewPresetName] = useState('');
  // Suchfilter und Zeilenlimit-Freigabe im Inline-Editor
  const [rowSearch, setRowSearch] = useState('');
  const [showAllRows, setShowAllRows] = useState(false);

  // Aktuelles Blatt-Objekt mit Fallback auf Blatt 0 auflösen
  const sheet = inspection.sheets[sheetIdx] ?? inspection.sheets[0];
  // Aktuelle Rohtabellenzeilen des gewählten Blatts stabil memorisieren
  const currentRows = useMemo(
    () => rowsBySheet[sheetIdx] ?? sheet?.rows ?? [],
    [rowsBySheet, sheetIdx, sheet],
  );
  // Erste Zeile als potenzielle Kopfzeile für Spaltennamen und Preset-Schlüssel herausziehen
  const currentHeaders = useMemo(() => currentRows[0] ?? [], [currentRows]);
  // Aktuelle Spaltenzuordnung für das sichtbare Blatt abrufen
  const mapping = useMemo(
    () => mappingsBySheet[sheetIdx] ?? sheet?.suggestedMapping ?? {},
    [mappingsBySheet, sheetIdx, sheet],
  );

  // Bei Blattwechsel ausschließlich Such- und Anzeigezustand im Editor zurücksetzen
  useEffect(() => {
    setRowSearch('');
    setShowAllRows(false);
  }, [sheetIdx]);

  /**
   * Aktualisiert ausschließlich die Spaltenzuordnung des aktuell sichtbaren Blatts.
   * @param nextMap Vollständige Spalten-zu-Zielfeld-Zuordnung für `sheetIdx`.
   */
  const setCurrentMapping = (nextMap: Record<number, MappableField>) => {
    setMappingsBySheet((prev) => ({ ...prev, [sheetIdx]: nextMap }));
  };

  /**
   * Berechnet Spaltenvorschläge für alle Blätter neu, sobald der Nutzer explizit die Kopfzeilen-Option umschaltet.
   * @param checked `true`, wenn die erste Zeile Spaltenüberschriften enthält; `false` für reine Datenzeilen.
   */
  const handleToggleHeaderRow = (checked: boolean) => {
    setHasHeaderRow(checked);
    setMappingsBySheet((prev) => {
      const updated = { ...prev };
      // Alle Tabellenblätter passend zum neuen Header-Modus neu vorschlagen
      inspection.sheets.forEach((s, idx) => {
        const rows = rowsBySheet[idx] ?? s.rows;
        const headers = rows[0] ?? [];
        const dataRows = checked ? rows.slice(1) : rows;
        updated[idx] = suggestColumnMapping(headers, dataRows, checked);
      });
      return updated;
    });
  };

  // Maximale Spaltenanzahl aus Header und ersten zehn Datenzeilen ermitteln
  const colCount = useMemo(() => {
    // Ohne gültiges Tabellenblatt 0 Spalten melden
    if (!sheet) return 0;
    return Math.max(
      currentHeaders.length,
      // Spaltenlängen der ersten bis zu 10 Zeilen als Grundlage prüfen
      ...currentRows.slice(0, 10).map((r) => r.length),
      0,
    );
  }, [sheet, currentHeaders, currentRows]);

  // Anzahl der resultierenden Datensätze abzüglich einer aktiven Kopfzeile berechnen
  const recordCount = useMemo(() => {
    // Ohne gültiges Blatt keine Datensätze zählen
    if (!sheet) return 0;
    return hasHeaderRow ? Math.max(0, currentRows.length - 1) : currentRows.length;
  }, [sheet, hasHeaderRow, currentRows]);

  /**
   * Übernimmt eine einzelne Zelländerung aus dem Inline-Dateneditor und füllt fehlende Spalten auf.
   * @param rowIdx Zeilenindex in `currentRows`.
   * @param colIdx Spaltenindex innerhalb der Zeile.
   * @param value Neuer Zellenwert als Text.
   */
  const handleCellChange = (rowIdx: number, colIdx: number, value: string) => {
    setRowsBySheet((prev) => {
      // Zeilenarray des aktuellen Blatts tief genug klonen, um State-Mutationen zu vermeiden
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      // Kurze Zeilen bei Bedarf bis zur Tabellenbreite mit Leerstrings auffüllen
      while (targetRows[rowIdx] && targetRows[rowIdx].length < colCount) {
        targetRows[rowIdx].push('');
      }
      // Geänderten Zellwert schreiben, sofern der Zeilenindex gültig ist
      if (targetRows[rowIdx]) {
        targetRows[rowIdx][colIdx] = value;
      }
      return { ...prev, [sheetIdx]: targetRows };
    });
  };

  /**
   * Fügt am Ende des aktuellen Tabellenblatts eine leere editierbare Zeile ein
   * und hebt das Zeilenlimit auf, damit die neue Zeile sofort sichtbar ist.
   */
  const handleAddRow = () => {
    setRowsBySheet((prev) => {
      // Bestehende Zeilen des aktiven Blatts kopieren und neue Leerzeile anhängen
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      targetRows.push(Array.from({ length: Math.max(1, colCount) }, () => ''));
      return { ...prev, [sheetIdx]: targetRows };
    });
    setShowAllRows(true);
  };

  /**
   * Entfernt eine einzelne Zeile aus der aktuellen Tabellenansicht.
   * @param rowIdx Zu löschender Zeilenindex.
   */
  const handleDeleteRow = (rowIdx: number) => {
    setRowsBySheet((prev) => {
      // Kopie der Zeilen anlegen und die gewählte Zeile entfernen
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      targetRows.splice(rowIdx, 1);
      return { ...prev, [sheetIdx]: targetRows };
    });
  };

  /**
   * Wendet eine gespeicherte Zuordnungsvorlage anhand normalisierter Spaltennamen auf das aktuelle Blatt an.
   * @param presetId ID der ausgewählten Vorlage aus `presets`.
   */
  const handleApplyPreset = (presetId: string) => {
    setSelectedPresetId(presetId);
    // Zugehörige Vorlage nachschlagen
    const preset = presets.find((p) => p.id === presetId);
    // Abbrechen, falls die Auswahl zurückgesetzt wurde oder kein Blatt existiert
    if (!preset || !sheet) return;
    const next: Record<number, MappableField> = { ...mapping };
    // Alle Spaltenköpfe gegen die gespeicherte Spalten-Zuordnung abgleichen
    currentHeaders.forEach((h, i) => {
      const key = h.trim().toLowerCase();
      // Nur Spalten überschreiben, für die in der Vorlage ein Zielfeld definiert wurde
      if (preset.mapping[key]) {
        next[i] = preset.mapping[key];
      }
    });
    setCurrentMapping(next);
  };

  /**
   * Speichert die aktuelle Spaltenzuordnung unter einem benutzerdefinierten Vorlagennamen
   * dauerhaft über `saveMappingPreset`.
   */
  const handleSavePreset = () => {
    // Leeren Vorlagennamen oder fehlendes Tabellenblatt abfangen
    if (!newPresetName.trim() || !sheet) return;
    const headerMap: Record<string, MappableField> = {};
    // Alle aktiv zugeordneten Spaltenüberschriften (ohne `ignore`) einsammeln
    currentHeaders.forEach((h, i) => {
      const key = h.trim().toLowerCase();
      // Nur Spalten mit gültigem Headernamen und echtem Zielfeld in die Vorlage aufnehmen
      if (key && mapping[i] && mapping[i] !== 'ignore') {
        headerMap[key] = mapping[i];
      }
    });
    const next = saveMappingPreset({
      id: generateId(),
      name: newPresetName.trim(),
      mapping: headerMap,
      createdAt: new Date().toISOString(),
    });
    setPresets(next);
    setNewPresetName('');
  };

  /**
   * Erstellt die normalisierten Kontakte und das Quellen-Label für das aktuelle Tabellenblatt.
   * @returns Objekt aus erzeugten Kontakten und Quellenbezeichnung oder `null` ohne aktives Blatt.
   */
  const buildCurrentImport = () => {
    // Schutzprüfung gegen fehlendes Blatt
    if (!sheet) return null;
    const contacts = buildContactsFromTable(
      currentRows,
      mapping,
      hasHeaderRow,
      inspection.fileName,
      defaultCountryCode,
    );
    // Bei mehrblättrigen Dateien den Blattnamen an den Dateinamen anhängen
    const label =
      inspection.sheets.length > 1
        ? `${inspection.fileName} (${sheet.sheetName})`
        : inspection.fileName;
    return { contacts, label };
  };

  /**
   * Bestätigt den Import des aktuellen Blatts und schließt anschließend diesen Dialog.
   */
  const handleConfirm = () => {
    const built = buildCurrentImport();
    // Bei leerem Ergebnis nichts weitergeben
    if (!built) return;
    onConfirm(built.contacts, built.label);
  };

  /**
   * Importiert das aktuelle Blatt, markiert es als erledigt und springt automatisch
   * zum nächsten noch nicht importierten Tabellenblatt.
   */
  const handleImportAndNext = () => {
    // Falls kein Keep-Open-Handler übergeben wurde, regulären Abschluss ausführen
    if (!onImportKeepOpen) {
      handleConfirm();
      return;
    }
    const built = buildCurrentImport();
    // Ohne erzeugtes Importergebnis nicht weiter springen
    if (!built) return;
    onImportKeepOpen(built.contacts, built.label);
    const nextSet = new Set(importedSheets);
    nextSet.add(sheetIdx);
    setImportedSheets(nextSet);

    // Nächstes noch nicht importiertes Blatt suchen, sonst sequentiell weiterschalten
    const nextIdx = inspection.sheets.findIndex((_, i) => !nextSet.has(i));
    // Falls noch ein offenes Blatt existiert, dorthin springen; sonst zum nächsten Index vorrücken
    if (nextIdx !== -1) {
      setSheetIdx(nextIdx);
    } else if (sheetIdx + 1 < inspection.sheets.length) {
      setSheetIdx(sheetIdx + 1);
    }
  };

  // Filtert alle Datenzeilen im Inline-Editor gemäß Suchtext und behält Original-Zeilenindizes bei
  const editorRowIndices = useMemo(() => {
    const startIdx = hasHeaderRow ? 1 : 0;
    const q = rowSearch.trim().toLowerCase();
    const indices: number[] = [];
    // Durchläuft jede Datenzeile ab `startIdx` und prüft, ob mindestens eine Zelle zum Suchbegriff passt
    for (let r = startIdx; r < currentRows.length; r++) {
      // Ohne Suchbegriff jede Zeile aufnehmen, sonst Teilstrings in den Zellen suchen
      if (!q || currentRows[r].some((cell) => cell.toLowerCase().includes(q))) {
        indices.push(r);
      }
    }
    return indices;
  }, [currentRows, hasHeaderRow, rowSearch]);

  // Begrenzt initial gerenderte Editor-Zeilen auf `INITIAL_EDITOR_LIMIT`, sofern nicht alle angefordert wurden
  const visibleEditorRows = showAllRows
    ? editorRowIndices
    : editorRowIndices.slice(0, INITIAL_EDITOR_LIMIT);

  // Sicherheitsabbruch, falls eine leere Tabelleninspektion übergeben wurde
  if (!sheet) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        {/* Modaler Kopfbereich */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div className="flex items-start gap-3">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#0078d4]/10 text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
              {/* Passendes Symbol für Access-Datenbank oder klassische Tabellenkalkulation wählen */}
              {inspection.fileKind === 'accdb' ? (
                <Database className="h-5 w-5" />
              ) : (
                <FileSpreadsheet className="h-5 w-5" />
              )}
            </div>
            <div>
              <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">
                {t.title} — <span className="text-[#0078d4] dark:text-[#4cc2ff]">{inspection.fileName}</span>
              </h3>
              <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">{t.subtitle}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Optionsleiste (Tab-Wechsel, Encoding-Hinweis, Kopfzeilen-Checkbox, Blätter, Vorlagen) */}
        <div className="space-y-3 border-b border-slate-100 bg-slate-50/70 px-6 py-3.5 dark:border-slate-800 dark:bg-slate-900/40">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              {/* Tab-Umschalter zwischen Spaltenzuordnung und Dateneditor */}
              <div className="inline-flex rounded-xl border border-slate-200 bg-white p-0.5 dark:border-slate-700 dark:bg-slate-900">
                <button
                  type="button"
                  onClick={() => setActiveTab('mapping')}
                  className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1 text-xs font-medium transition-colors ${
                    activeTab === 'mapping'
                      ? 'bg-[#0078d4] text-white dark:bg-[#4cc2ff] dark:text-slate-950'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-300'
                  }`}
                >
                  <Columns className="h-3.5 w-3.5" />
                  {t.tabMapping}
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('editor')}
                  className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1 text-xs font-medium transition-colors ${
                    activeTab === 'editor'
                      ? 'bg-[#0078d4] text-white dark:bg-[#4cc2ff] dark:text-slate-950'
                      : 'text-slate-600 hover:text-slate-900 dark:text-slate-300'
                  }`}
                >
                  <Table2 className="h-3.5 w-3.5" />
                  {t.tabEditor}
                </button>
              </div>

              {/* Zeigt an, falls die Textcodierung (z. B. CP1252/Latin-1) automatisch repariert wurde */}
              {inspection.encodingRepaired && (
                <div className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                  <Sparkles className="h-3.5 w-3.5" />
                  {t.encodingRepaired.replace('{encoding}', inspection.detectedEncoding)}
                </div>
              )}

              {/* Kompakte Kennzahl über die Anzahl aktiv zugeordneter Spalten */}
              {colCount > 0 && (
                <div className="inline-flex items-center gap-1.5 rounded-lg bg-[#0078d4]/10 px-2.5 py-1 text-xs font-medium text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
                  <CheckCircle2 className="h-3.5 w-3.5" />
                  {t.mappedSummary
                    .replace(
                      '{mapped}',
                      String(
                        // Alle Spalten zählen, die aktuell einem konkreten Outlook-Zielfeld zugeordnet sind
                        Array.from({ length: colCount }).filter(
                          (_, i) => (mapping[i] ?? 'ignore') !== 'ignore',
                        ).length,
                      ),
                    )
                    .replace('{total}', String(colCount))}
                </div>
              )}
            </div>

            <label className="inline-flex cursor-pointer items-center gap-2 text-xs font-medium text-slate-700 dark:text-slate-300">
              <input
                type="checkbox"
                checked={hasHeaderRow}
                onChange={(e) => handleToggleHeaderRow(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
              />
              {t.hasHeaderLabel}
            </label>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-4">
              {/* Tabellenblatt- bzw. Access-Tabellen-Auswahl anzeigen, sobald mehrere Blätter oder eine Access-DB vorliegen */}
              {(inspection.sheets.length > 1 || inspection.fileKind === 'accdb') && (
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-medium text-slate-600 dark:text-slate-400">
                    {inspection.fileKind === 'accdb' ? t.accessTableLabel : t.sheetLabel}
                  </span>
                  <div className="flex flex-wrap gap-1">
                    {/* Durchläuft alle erkannten Blätter/Tabellen und zeigt Zeilenzahl sowie Importstatus */}
                    {inspection.sheets.map((s, idx) => {
                      // Zeilenzahl aus der ggf. im Editor bearbeiteten Blattkopie berechnen
                      const rowTotal = rowsBySheet[idx]
                        ? Math.max(0, rowsBySheet[idx].length - (hasHeaderRow ? 1 : 0))
                        : s.rowCount;
                      const done = importedSheets.has(idx);
                      return (
                        <button
                          key={s.sheetName}
                          type="button"
                          onClick={() => setSheetIdx(idx)}
                          className={`inline-flex items-center gap-1 rounded-lg px-2.5 py-1 text-xs font-medium ${
                            sheetIdx === idx
                              ? 'bg-[#0078d4] text-white dark:bg-[#4cc2ff] dark:text-slate-950'
                              : done
                                ? 'bg-emerald-50 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300'
                                : 'bg-white text-slate-700 hover:bg-slate-100 dark:bg-slate-800 dark:text-slate-300'
                          }`}
                        >
                          {/* Grünes Häkchen einblenden, wenn das Blatt bereits importiert wurde */}
                          {done && <Check className="h-3 w-3" />}
                          {s.sheetName} ({rowTotal})
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Vorlagen-Steuerung nur im Zuordnungs-Tab anzeigen */}
            {activeTab === 'mapping' && (
              <div className="flex flex-wrap items-center gap-2">
                {/* Auswahlfeld für gespeicherte Vorlagen nur anzeigen, wenn bereits Vorlagen existieren */}
                {presets.length > 0 && (
                  <div className="flex items-center gap-1">
                    <select
                      value={selectedPresetId}
                      onChange={(e) => handleApplyPreset(e.target.value)}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                    >
                      <option value="">{t.presetSelect}</option>
                      {/* Listet alle gespeicherten Mapping-Vorlagen als wählbare Optionen auf */}
                      {presets.map((p) => (
                        <option key={p.id} value={p.id}>
                          {p.name}
                        </option>
                      ))}
                    </select>
                    {/* Löschen-Button einblenden, sobald eine Vorlage ausgewählt ist */}
                    {selectedPresetId && (
                      <button
                        type="button"
                        onClick={() => {
                          setPresets(deleteMappingPreset(selectedPresetId));
                          setSelectedPresetId('');
                        }}
                        title={t.presetDeleteBtn}
                        className="rounded-lg p-1.5 text-slate-400 hover:text-red-600"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>
                )}

                {/* Neue Vorlage speichern ist nur bei aktiver Spaltenkopfzeile sinnvoll */}
                {hasHeaderRow && (
                  <div className="flex items-center gap-1.5">
                    <input
                      value={newPresetName}
                      onChange={(e) => setNewPresetName(e.target.value)}
                      placeholder={t.presetSavePlaceholder}
                      className="w-44 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    />
                    <button
                      type="button"
                      disabled={!newPresetName.trim()}
                      onClick={handleSavePreset}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                    >
                      <BookmarkPlus className="h-3.5 w-3.5" />
                      {t.presetSaveBtn}
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        {/* Inhalt je nach gewähltem Tab: Spaltenzuordnung ODER Inline-Dateneditor */}
        {activeTab === 'mapping' ? (
          <div className="flex-1 overflow-y-auto px-6 py-4">
            {/* Prüft vorab auf nummerierte Mehrpersonen-Spalten (z. B. Ansprechpartner 1 & 2) */}
            {(() => {
              // Personengruppen nur bei aktiver Kopfzeile analysieren
              const personGroups = hasHeaderRow
                ? detectTablePersonGroups(currentHeaders, mapping)
                : { isMultiPerson: false, personIndices: [], columnPersonIndex: {} };
              return (
                <>
                  {/* Hinweisbanner einblenden, wenn eine Zeile in mehrere Einzelkontakte aufgesplittet wird */}
                  {personGroups.isMultiPerson && (
                    <div className="mb-3 flex items-center gap-2 rounded-xl border border-purple-200 bg-purple-50 px-3.5 py-2 text-xs text-purple-900 dark:border-purple-900/60 dark:bg-purple-950/40 dark:text-purple-200">
                      <Sparkles className="h-4 w-4 shrink-0 text-purple-600 dark:text-purple-400" />
                      <span>
                        {t.multiPersonBanner
                          .replace('{count}', String(personGroups.personIndices.length))
                          .replace(
                            '{list}',
                            // Formatiert alle erkannten Personennummern für den Hinweistext
                            personGroups.personIndices
                              .map((n) => t.personLabel.replace('{index}', String(n)))
                              .join(', '),
                          )}
                      </span>
                    </div>
                  )}
                  <table className="w-full text-left text-sm">
                    <thead>
                      <tr className="border-b border-slate-200 text-xs font-semibold text-slate-500 uppercase dark:border-slate-800 dark:text-slate-400">
                        <th className="py-2 pr-4">{t.colSource}</th>
                        <th className="w-64 py-2">{t.colTarget}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                      {/* Durchläuft alle Spalten des Blatts zur Darstellung von Beispielwerten und Ziel-Dropdown */}
                      {Array.from({ length: colCount }).map((_, idx) => {
                        const fallbackColLabel = t.columnFallback.replace(
                          '{index}',
                          String(idx + 1),
                        );
                        // Spaltenüberschrift aus Zeile 0 oder generischen Spaltennamen verwenden
                        const header = hasHeaderRow
                          ? currentHeaders[idx] || fallbackColLabel
                          : fallbackColLabel;
                        const dataRows = hasHeaderRow ? currentRows.slice(1) : currentRows;
                        // Bis zu 3 nicht-leere Beispielwerte aus den ersten 50 Datenzeilen extrahieren
                        const samples = dataRows
                          .slice(0, 50)
                          .map((r) => (r[idx] ?? '').trim())
                          .filter(Boolean)
                          .slice(0, 3);
                        const mapped = mapping[idx] ?? 'ignore';
                        // Zugehörigen Personen-Index (oder `null` für gemeinsame Firmenfelder) ermitteln
                        const pIdx = personGroups.isMultiPerson
                          ? personGroups.columnPersonIndex[idx] ?? null
                          : null;

                        return (
                          <tr key={idx}>
                            <td className="py-2.5 pr-4 align-top">
                              <div className="flex flex-wrap items-center gap-1.5">
                                <span className="font-medium text-slate-900 dark:text-slate-100">
                                  {header}
                                </span>
                                {/* Personen-/Shared-Badge bei Multi-Personen-Tabellen für zugeordnete Spalten anzeigen */}
                                {personGroups.isMultiPerson && mapped !== 'ignore' && (
                                  <span
                                    className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                                      pIdx !== null
                                        ? 'bg-purple-100 text-purple-800 dark:bg-purple-950/70 dark:text-purple-200'
                                        : 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-300'
                                    }`}
                                  >
                                    {pIdx !== null
                                      ? t.personLabel.replace('{index}', String(pIdx))
                                      : t.sharedFieldLabel}
                                  </span>
                                )}
                              </div>
                              <div className="mt-1 flex flex-wrap gap-1.5">
                                {/* Beispielwerte als Chips anzeigen oder Platzhalter bei komplett leeren Spalten */}
                                {samples.length > 0 ? (
                                  // Rendert jeden gefundenen Beispielwert als kompakten Text-Chip
                                  samples.map((s, sIdx) => (
                                    <span
                                      key={sIdx}
                                      className="max-w-[220px] truncate rounded bg-slate-100 px-2 py-0.5 text-[11px] text-slate-600 dark:bg-slate-800 dark:text-slate-300"
                                    >
                                      {s}
                                    </span>
                                  ))
                                ) : (
                                  <span className="text-[11px] text-slate-400">—</span>
                                )}
                              </div>
                            </td>
                            <td className="py-2.5 align-top">
                              <select
                                value={mapped}
                                onChange={(e) =>
                                  setCurrentMapping({
                                    ...mapping,
                                    [idx]: e.target.value as MappableField,
                                  })
                                }
                                className={`w-full rounded-lg border px-2.5 py-1.5 text-xs font-medium focus:outline-none ${
                                  mapped === 'ignore'
                                    ? 'border-slate-200 bg-slate-50 text-slate-500 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-400'
                                    : 'border-[#0078d4]/40 bg-[#0078d4]/5 text-[#0078d4] dark:border-[#4cc2ff]/40 dark:bg-[#4cc2ff]/10 dark:text-[#4cc2ff]'
                                }`}
                              >
                                {/* Alle möglichen Kontakt-Zielfelder im Dropdown zur Auswahl anbieten */}
                                {ALL_FIELDS.map((f) => (
                                  <option key={f} value={f}>
                                    {t.fields[f]}
                                  </option>
                                ))}
                              </select>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </>
              );
            })()}
          </div>
        ) : (
          <div className="flex flex-1 flex-col overflow-hidden px-6 py-4">
            <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
              <div className="relative flex-1 min-w-[200px] max-w-sm">
                <Search className="pointer-events-none absolute top-1/2 left-2.5 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  value={rowSearch}
                  onChange={(e) => setRowSearch(e.target.value)}
                  placeholder={t.searchRowsPlaceholder}
                  className="w-full rounded-lg border border-slate-200 bg-slate-50 py-1.5 pr-3 pl-8 text-xs text-slate-900 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                />
              </div>

              <div className="flex items-center gap-2">
                {/* Hinweis anzeigen, dass Inline-Änderungen an Access-Tabellen die Originaldatei nicht überschreiben */}
                {inspection.fileKind === 'accdb' && (
                  <span className="text-[11px] text-slate-500 dark:text-slate-400">
                    {t.accdbReadOnlyHint}
                  </span>
                )}
                <button
                  type="button"
                  onClick={handleAddRow}
                  className="inline-flex items-center gap-1 rounded-lg border border-[#0078d4]/40 bg-[#0078d4]/10 px-3 py-1.5 text-xs font-medium text-[#0078d4] hover:bg-[#0078d4]/15 dark:border-[#4cc2ff]/40 dark:text-[#4cc2ff]"
                >
                  <Plus className="h-3.5 w-3.5" />
                  {t.addRow}
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-auto rounded-xl border border-slate-200 dark:border-slate-800">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 dark:bg-slate-800 dark:text-slate-200">
                  <tr>
                    <th className="w-10 border-b border-slate-200 px-2 py-2 text-center font-medium dark:border-slate-700">
                      #
                    </th>
                    {/* Spaltenköpfe für jede Spalte des aktiven Tabellenblatts rendern */}
                    {Array.from({ length: colCount }).map((_, cIdx) => (
                      <th
                        key={cIdx}
                        className="min-w-[140px] border-b border-slate-200 px-2.5 py-2 font-semibold dark:border-slate-700"
                      >
                        {hasHeaderRow
                          ? currentHeaders[cIdx] || `Spalte ${cIdx + 1}`
                          : `Spalte ${cIdx + 1}`}
                      </th>
                    ))}
                    <th className="w-10 border-b border-slate-200 px-2 py-2 dark:border-slate-700" />
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {/* Rendert jede sichtbare (ggf. gefilterte) Datenzeile als editierbare Eingabefelder */}
                  {visibleEditorRows.map((rowIdx) => {
                    const row = currentRows[rowIdx] ?? [];
                    return (
                      <tr key={rowIdx} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                        <td className="px-2 py-1 text-center text-[11px] text-slate-400">
                          {hasHeaderRow ? rowIdx : rowIdx + 1}
                        </td>
                        {/* Erzeugt für jede Tabellenspalte eine direkt editierbare Input-Zelle */}
                        {Array.from({ length: colCount }).map((_, cIdx) => (
                          <td key={cIdx} className="p-1">
                            <input
                              value={row[cIdx] ?? ''}
                              onChange={(e) => handleCellChange(rowIdx, cIdx, e.target.value)}
                              className="w-full rounded border border-transparent bg-transparent px-1.5 py-1 text-xs text-slate-800 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:text-slate-100 dark:focus:bg-slate-900"
                            />
                          </td>
                        ))}
                        <td className="px-1 py-1 text-center">
                          <button
                            type="button"
                            onClick={() => handleDeleteRow(rowIdx)}
                            title={t.deleteRow}
                            className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Schaltfläche zum Aufklappen weiterer Zeilen einblenden, falls das Anzeigelimit greift */}
            {!showAllRows && editorRowIndices.length > INITIAL_EDITOR_LIMIT && (
              <div className="mt-2 flex justify-center">
                <button
                  type="button"
                  onClick={() => setShowAllRows(true)}
                  className="rounded-lg border border-slate-200 px-3 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300"
                >
                  {t.showAllRows.replace('{count}', String(editorRowIndices.length))}
                </button>
              </div>
            )}
          </div>
        )}

        {/* Fußbereich mit Datensatzzähler und Importaktionen */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 px-6 py-4 dark:border-slate-800">
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-400">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
            {t.previewCount.replace('{count}', String(recordCount))}
          </span>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={onCancel}
              className="rounded-xl border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              {t.cancel}
            </button>
            {/* Bei mehrblättrigen Workbooks oder Access-DBs Option zum direkten Weiterspringen anbieten */}
            {inspection.sheets.length > 1 && onImportKeepOpen && (
              <button
                type="button"
                onClick={handleImportAndNext}
                className="rounded-xl border border-[#0078d4] px-4 py-2 text-xs font-semibold text-[#0078d4] hover:bg-[#0078d4]/10 dark:border-[#4cc2ff] dark:text-[#4cc2ff]"
              >
                {t.importAndNext}
              </button>
            )}
            <button
              type="button"
              onClick={handleConfirm}
              className="rounded-xl bg-[#0078d4] px-5 py-2 text-xs font-semibold text-white hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
            >
              {inspection.sheets.length > 1 ? t.confirmClose : t.confirm}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
