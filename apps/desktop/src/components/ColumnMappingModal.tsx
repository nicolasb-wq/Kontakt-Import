import { useEffect, useMemo, useState } from 'react';
import {
  BookmarkPlus,
  CheckCircle2,
  Database,
  FileSpreadsheet,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import {
  buildContactsFromTable,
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

export function ColumnMappingModal({
  inspection,
  language,
  defaultCountryCode,
  onCancel,
  onConfirm,
}: ColumnMappingModalProps) {
  const t = translations[language].mapping;
  const [sheetIdx, setSheetIdx] = useState(0);
  const [hasHeaderRow, setHasHeaderRow] = useState(true);
  const [mapping, setMapping] = useState<Record<number, MappableField>>(
    () => inspection.sheets[0]?.suggestedMapping ?? {},
  );
  const [presets, setPresets] = useState<MappingPreset[]>(() => loadMappingPresets());
  const [selectedPresetId, setSelectedPresetId] = useState('');
  const [newPresetName, setNewPresetName] = useState('');

  const sheet = inspection.sheets[sheetIdx] ?? inspection.sheets[0];

  useEffect(() => {
    if (!sheet) return;
    const dataRows = hasHeaderRow ? sheet.rows.slice(1) : sheet.rows;
    setMapping(suggestColumnMapping(sheet.headers, dataRows, hasHeaderRow));
  }, [sheetIdx, hasHeaderRow, sheet]);

  const colCount = useMemo(() => {
    if (!sheet) return 0;
    return Math.max(sheet.headers.length, ...sheet.rows.slice(0, 6).map((r) => r.length), 0);
  }, [sheet]);

  const recordCount = useMemo(() => {
    if (!sheet) return 0;
    return hasHeaderRow ? Math.max(0, sheet.rows.length - 1) : sheet.rows.length;
  }, [sheet, hasHeaderRow]);

  const handleApplyPreset = (presetId: string) => {
    setSelectedPresetId(presetId);
    const preset = presets.find((p) => p.id === presetId);
    if (!preset || !sheet) return;
    const next: Record<number, MappableField> = { ...mapping };
    sheet.headers.forEach((h, i) => {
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
    sheet.headers.forEach((h, i) => {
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

  const handleConfirm = () => {
    if (!sheet) return;
    const contacts = buildContactsFromTable(
      sheet.rows,
      mapping,
      hasHeaderRow,
      inspection.fileName,
      defaultCountryCode,
    );
    const label =
      inspection.sheets.length > 1
        ? `${inspection.fileName} (${sheet.sheetName})`
        : inspection.fileName;
    onConfirm(contacts, label);
  };

  if (!sheet) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4 backdrop-blur-[2px]">
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#1e222a]">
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
          {inspection.encodingRepaired && (
            <div className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
              <Sparkles className="h-3.5 w-3.5" />
              {t.encodingRepaired.replace('{encoding}', inspection.detectedEncoding)}
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-4">
              {(inspection.sheets.length > 1 || inspection.fileKind === 'accdb') && (
                <div className="flex items-center gap-2">
                  <span className="text-xs font-medium text-slate-600 dark:text-slate-400">
                    {inspection.fileKind === 'accdb' ? t.accessTableLabel : t.sheetLabel}
                  </span>
                  <div className="flex flex-wrap gap-1">
                    {inspection.sheets.map((s, idx) => (
                      <button
                        key={s.sheetName}
                        type="button"
                        onClick={() => setSheetIdx(idx)}
                        className={`rounded-lg px-2.5 py-1 text-xs font-medium ${
                          sheetIdx === idx
                            ? 'bg-[#0078d4] text-white dark:bg-[#4cc2ff] dark:text-slate-950'
                            : 'bg-white text-slate-700 hover:bg-slate-100 dark:bg-slate-800 dark:text-slate-300'
                        }`}
                      >
                        {s.sheetName} ({s.rowCount})
                      </button>
                    ))}
                  </div>
                </div>
              )}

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

            {/* Presets */}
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
          </div>
        </div>

        {/* Mapping Table */}
        <div className="flex-1 overflow-y-auto px-6 py-4">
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
                  ? sheet.headers[idx] || `Spalte ${idx + 1}`
                  : `Spalte ${idx + 1}`;
                const dataRows = hasHeaderRow ? sheet.rows.slice(1) : sheet.rows;
                const samples = dataRows
                  .slice(0, 3)
                  .map((r) => r[idx])
                  .filter(Boolean);
                const mapped = mapping[idx] ?? 'ignore';

                return (
                  <tr key={idx}>
                    <td className="py-2.5 pr-4 align-top">
                      <div className="font-medium text-slate-900 dark:text-slate-100">{header}</div>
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
                          setMapping({ ...mapping, [idx]: e.target.value as MappableField })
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
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 px-6 py-4 dark:border-slate-800">
          <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 dark:text-slate-400">
            <CheckCircle2 className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
            {t.previewCount.replace('{count}', String(recordCount))}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onCancel}
              className="rounded-xl border border-slate-200 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              {t.cancel}
            </button>
            <button
              type="button"
              onClick={handleConfirm}
              className="rounded-xl bg-[#0078d4] px-5 py-2 text-xs font-semibold text-white hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
            >
              {t.confirm}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
