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

interface ColumnMappingModalProps {
  inspection: TabularInspection;
  language: Language;
  defaultCountryCode?: string;
  onCancel: () => void;
  onImportKeepOpen?: (contacts: Contact[], sourceLabel: string) => void;
  onConfirm: (contacts: Contact[], sourceLabel: string) => void;
}

const ALL_FIELDS: MappableField[] = [
  'ignore',
  'title',
  'firstName',
  'middleName',
  'lastName',
  'fullName',
  'company',
  'department',
  'jobTitle',
  'email',
  'email2',
  'mobile',
  'businessPhone',
  'homePhone',
  'street',
  'postalCode',
  'city',
  'state',
  'country',
  'website',
  'birthday',
  'notes',
  'categories',
  'photoUrl',
];

const INITIAL_EDITOR_LIMIT = 200;

export function ColumnMappingModal({
  inspection,
  language,
  defaultCountryCode,
  onCancel,
  onImportKeepOpen,
  onConfirm,
}: ColumnMappingModalProps) {
  const t = translations[language].mapping;
  const [sheetIdx, setSheetIdx] = useState(0);
  const [activeTab, setActiveTab] = useState<'mapping' | 'editor'>('mapping');
  const [hasHeaderRow, setHasHeaderRow] = useState(true);
  const [rowsBySheet, setRowsBySheet] = useState<Record<number, string[][]>>(() => {
    const init: Record<number, string[][]> = {};
    inspection.sheets.forEach((s, idx) => {
      init[idx] = s.rows.map((r) => [...r]);
    });
    return init;
  });
  const [importedSheets, setImportedSheets] = useState<Set<number>>(() => new Set());
  const [mapping, setMapping] = useState<Record<number, MappableField>>(
    () => inspection.sheets[0]?.suggestedMapping ?? {},
  );
  const [presets, setPresets] = useState<MappingPreset[]>(() => loadMappingPresets());
  const [selectedPresetId, setSelectedPresetId] = useState('');
  const [newPresetName, setNewPresetName] = useState('');
  const [rowSearch, setRowSearch] = useState('');
  const [showAllRows, setShowAllRows] = useState(false);

  const sheet = inspection.sheets[sheetIdx] ?? inspection.sheets[0];
  const currentRows = useMemo(
    () => rowsBySheet[sheetIdx] ?? sheet?.rows ?? [],
    [rowsBySheet, sheetIdx, sheet],
  );
  const currentHeaders = useMemo(() => currentRows[0] ?? [], [currentRows]);

  useEffect(() => {
    if (!sheet) return;
    const rows = rowsBySheet[sheetIdx] ?? sheet.rows;
    const headers = rows[0] ?? [];
    const dataRows = hasHeaderRow ? rows.slice(1) : rows;
    setMapping(suggestColumnMapping(headers, dataRows, hasHeaderRow));
    setRowSearch('');
    setShowAllRows(false);
  }, [sheetIdx, hasHeaderRow, sheet]);

  const colCount = useMemo(() => {
    if (!sheet) return 0;
    return Math.max(
      currentHeaders.length,
      ...currentRows.slice(0, 10).map((r) => r.length),
      0,
    );
  }, [sheet, currentHeaders, currentRows]);

  const recordCount = useMemo(() => {
    if (!sheet) return 0;
    return hasHeaderRow ? Math.max(0, currentRows.length - 1) : currentRows.length;
  }, [sheet, hasHeaderRow, currentRows]);

  const handleCellChange = (rowIdx: number, colIdx: number, value: string) => {
    setRowsBySheet((prev) => {
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      while (targetRows[rowIdx] && targetRows[rowIdx].length < colCount) {
        targetRows[rowIdx].push('');
      }
      if (targetRows[rowIdx]) {
        targetRows[rowIdx][colIdx] = value;
      }
      return { ...prev, [sheetIdx]: targetRows };
    });
  };

  const handleAddRow = () => {
    setRowsBySheet((prev) => {
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      targetRows.push(Array.from({ length: Math.max(1, colCount) }, () => ''));
      return { ...prev, [sheetIdx]: targetRows };
    });
    setShowAllRows(true);
  };

  const handleDeleteRow = (rowIdx: number) => {
    setRowsBySheet((prev) => {
      const targetRows = (prev[sheetIdx] ?? sheet?.rows ?? []).map((r) => [...r]);
      targetRows.splice(rowIdx, 1);
      return { ...prev, [sheetIdx]: targetRows };
    });
  };

  const handleApplyPreset = (presetId: string) => {
    setSelectedPresetId(presetId);
    const preset = presets.find((p) => p.id === presetId);
    if (!preset || !sheet) return;
    const next: Record<number, MappableField> = { ...mapping };
    currentHeaders.forEach((h, i) => {
      const key = h.trim().toLowerCase();
      if (preset.mapping[key]) {
        next[i] = preset.mapping[key];
      }
    });
    setMapping(next);
  };

  const handleSavePreset = () => {
    if (!newPresetName.trim() || !sheet) return;
    const headerMap: Record<string, MappableField> = {};
    currentHeaders.forEach((h, i) => {
      const key = h.trim().toLowerCase();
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

  const buildCurrentImport = () => {
    if (!sheet) return null;
    const contacts = buildContactsFromTable(
      currentRows,
      mapping,
      hasHeaderRow,
      inspection.fileName,
      defaultCountryCode,
    );
    const label =
      inspection.sheets.length > 1
        ? `${inspection.fileName} (${sheet.sheetName})`
        : inspection.fileName;
    return { contacts, label };
  };

  const handleConfirm = () => {
    const built = buildCurrentImport();
    if (!built) return;
    onConfirm(built.contacts, built.label);
  };

  const handleImportAndNext = () => {
    if (!onImportKeepOpen) {
      handleConfirm();
      return;
    }
    const built = buildCurrentImport();
    if (!built) return;
    onImportKeepOpen(built.contacts, built.label);
    const nextSet = new Set(importedSheets);
    nextSet.add(sheetIdx);
    setImportedSheets(nextSet);

    const nextIdx = inspection.sheets.findIndex((_, i) => !nextSet.has(i));
    if (nextIdx !== -1) {
      setSheetIdx(nextIdx);
    } else if (sheetIdx + 1 < inspection.sheets.length) {
      setSheetIdx(sheetIdx + 1);
    }
  };

  const editorRowIndices = useMemo(() => {
    const startIdx = hasHeaderRow ? 1 : 0;
    const q = rowSearch.trim().toLowerCase();
    const indices: number[] = [];
    for (let r = startIdx; r < currentRows.length; r++) {
      if (!q || currentRows[r].some((cell) => cell.toLowerCase().includes(q))) {
        indices.push(r);
      }
    }
    return indices;
  }, [currentRows, hasHeaderRow, rowSearch]);

  const visibleEditorRows = showAllRows
    ? editorRowIndices
    : editorRowIndices.slice(0, INITIAL_EDITOR_LIMIT);

  if (!sheet) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div className="flex items-start gap-3">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#0078d4]/10 text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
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

        {/* Options Bar */}
        <div className="space-y-3 border-b border-slate-100 bg-slate-50/70 px-6 py-3.5 dark:border-slate-800 dark:bg-slate-900/40">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              {/* Tab Switcher */}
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

              {inspection.encodingRepaired && (
                <div className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                  <Sparkles className="h-3.5 w-3.5" />
                  {t.encodingRepaired.replace('{encoding}', inspection.detectedEncoding)}
                </div>
              )}
            </div>

            <label className="inline-flex cursor-pointer items-center gap-2 text-xs font-medium text-slate-700 dark:text-slate-300">
              <input
                type="checkbox"
                checked={hasHeaderRow}
                onChange={(e) => setHasHeaderRow(e.target.checked)}
                className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
              />
              {t.hasHeaderLabel}
            </label>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-4">
              {(inspection.sheets.length > 1 || inspection.fileKind === 'accdb') && (
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-medium text-slate-600 dark:text-slate-400">
                    {inspection.fileKind === 'accdb' ? t.accessTableLabel : t.sheetLabel}
                  </span>
                  <div className="flex flex-wrap gap-1">
                    {inspection.sheets.map((s, idx) => {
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
                          {done && <Check className="h-3 w-3" />}
                          {s.sheetName} ({rowTotal})
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Presets (only in mapping tab) */}
            {activeTab === 'mapping' && (
              <div className="flex flex-wrap items-center gap-2">
                {presets.length > 0 && (
                  <div className="flex items-center gap-1">
                    <select
                      value={selectedPresetId}
                      onChange={(e) => handleApplyPreset(e.target.value)}
                      className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                    >
                      <option value="">{t.presetSelect}</option>
                      {presets.map((p) => (
                        <option key={p.id} value={p.id}>
                          {p.name}
                        </option>
                      ))}
                    </select>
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

        {/* Tab 1: Mapping Table OR Tab 2: Inline Data Editor */}
        {activeTab === 'mapping' ? (
          <div className="flex-1 overflow-y-auto px-6 py-4">
            {(() => {
              const personGroups = hasHeaderRow
                ? detectTablePersonGroups(currentHeaders, mapping)
                : { isMultiPerson: false, personIndices: [], columnPersonIndex: {} };
              return (
                <>
                  {personGroups.isMultiPerson && (
                    <div className="mb-3 flex items-center gap-2 rounded-xl border border-purple-200 bg-purple-50 px-3.5 py-2 text-xs text-purple-900 dark:border-purple-900/60 dark:bg-purple-950/40 dark:text-purple-200">
                      <Sparkles className="h-4 w-4 shrink-0 text-purple-600 dark:text-purple-400" />
                      <span>
                        {language === 'de'
                          ? `${personGroups.personIndices.length} Personen pro Zeile erkannt (${personGroups.personIndices.map((n) => `Person ${n}`).join(', ')}) — jede Zeile wird automatisch in separate Outlook-Kontakte aufgeteilt (gemeinsame Felder wie Adresse/Firma werden für beide übernommen).`
                          : `${personGroups.personIndices.length} people per row detected (${personGroups.personIndices.map((n) => `Person ${n}`).join(', ')}) — each row will automatically split into separate Outlook contacts sharing common fields.`}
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
                      {Array.from({ length: colCount }).map((_, idx) => {
                        const header = hasHeaderRow
                          ? currentHeaders[idx] || `Spalte ${idx + 1}`
                          : `Spalte ${idx + 1}`;
                        const dataRows = hasHeaderRow ? currentRows.slice(1) : currentRows;
                        const samples = dataRows
                          .slice(0, 3)
                          .map((r) => r[idx])
                          .filter(Boolean);
                        const mapped = mapping[idx] ?? 'ignore';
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
                                {personGroups.isMultiPerson && mapped !== 'ignore' && (
                                  <span
                                    className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                                      pIdx !== null
                                        ? 'bg-purple-100 text-purple-800 dark:bg-purple-950/70 dark:text-purple-200'
                                        : 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-300'
                                    }`}
                                  >
                                    {pIdx !== null
                                      ? `Person ${pIdx}`
                                      : language === 'de'
                                        ? 'Gemeinsam'
                                        : 'Shared'}
                                  </span>
                                )}
                              </div>
                              <div className="mt-1 flex flex-wrap gap-1.5">
                                {samples.length > 0 ? (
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
                                  setMapping({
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
                  {visibleEditorRows.map((rowIdx) => {
                    const row = currentRows[rowIdx] ?? [];
                    return (
                      <tr key={rowIdx} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                        <td className="px-2 py-1 text-center text-[11px] text-slate-400">
                          {hasHeaderRow ? rowIdx : rowIdx + 1}
                        </td>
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

        {/* Footer */}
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
