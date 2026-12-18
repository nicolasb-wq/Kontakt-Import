import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Building2,
  CheckCircle2,
  Copy,
  List,
  Mail,
  Pencil,
  Phone,
  Plus,
  RefreshCw,
  Search,
  Trash2,
} from 'lucide-react';
import {
  groupContactsByCompany,
  type Contact,
  type DuplicateAction,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import { EditDrawer } from './EditDrawer';

interface ReviewStepProps {
  contacts: Contact[];
  language: Language;
  isCheckingOutlook: boolean;
  onUpdateContact: (updated: Contact) => void;
  onDeleteContact: (id: string) => void;
  onToggleSelect: (id: string) => void;
  onToggleSelectAll: (selected: boolean) => void;
  onChangeDuplicateAction: (id: string, action: DuplicateAction) => void;
  onCheckOutlookDuplicates: () => Promise<void>;
  onAddMoreFiles: () => void;
  onContinueToSave: () => void;
}

export function ReviewStep({
  contacts,
  language,
  isCheckingOutlook,
  onUpdateContact,
  onDeleteContact,
  onToggleSelect,
  onToggleSelectAll,
  onChangeDuplicateAction,
  onCheckOutlookDuplicates,
  onAddMoreFiles,
  onContinueToSave,
}: ReviewStepProps) {
  const t = translations[language].review;
  const [search, setSearch] = useState('');
  const [grouped, setGrouped] = useState(false);
  const [editing, setEditing] = useState<Contact | null>(null);

  const stats = useMemo(() => {
    let selected = 0;
    let warnings = 0;
    let fileDupes = 0;
    let outlookDupes = 0;
    for (const c of contacts) {
      if (c.selected) selected++;
      if (c.warnings.length > 0) warnings++;
      if (c.duplicate?.source === 'file') fileDupes++;
      if (c.duplicate?.source === 'outlook') outlookDupes++;
    }
    return { total: contacts.length, selected, warnings, fileDupes, outlookDupes };
  }, [contacts]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return contacts;
    return contacts.filter((c) => {
      const hay = [
        c.displayName,
        c.company,
        c.jobTitle,
        c.sourceFile,
        ...c.emails.map((e) => e.address),
        ...c.phones.map((p) => p.number),
      ]
        .filter(Boolean)
        .join(' ')
        .toLowerCase();
      return hay.includes(q);
    });
  }, [contacts, search]);

  const groups = useMemo(
    () => (grouped ? groupContactsByCompany(filtered, t.noCompany) : []),
    [filtered, grouped, t.noCompany],
  );

  const allSelected = contacts.length > 0 && stats.selected === contacts.length;

  const renderRow = (c: Contact) => (
    <tr
      key={c.id}
      className={`border-t border-slate-100 transition-colors hover:bg-slate-50/80 dark:border-slate-800 dark:hover:bg-slate-800/40 ${
        !c.selected ? 'opacity-50' : ''
      }`}
    >
      <td className="px-4 py-3 align-top">
        <input
          type="checkbox"
          checked={c.selected}
          onChange={() => onToggleSelect(c.id)}
          className="mt-1 h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
        />
      </td>

      <td className="px-4 py-3 align-top">
        <div className="font-medium text-slate-900 dark:text-slate-100">
          {c.title ? `${c.title} ` : ''}
          {c.displayName}
        </div>
        {c.jobTitle && (
          <div className="text-xs text-slate-500 dark:text-slate-400">
            {c.jobTitle}
            {c.department ? ` · ${c.department}` : ''}
          </div>
        )}
        <div className="mt-0.5 text-[11px] text-slate-400">{c.sourceFile}</div>
      </td>

      <td className="px-4 py-3 align-top text-sm text-slate-700 dark:text-slate-300">
        {c.company || <span className="text-slate-400">—</span>}
        {c.addresses[0]?.city && (
          <div className="text-xs text-slate-400">
            {[c.addresses[0].postalCode, c.addresses[0].city].filter(Boolean).join(' ')}
          </div>
        )}
      </td>

      <td className="px-4 py-3 align-top text-xs">
        <div className="space-y-1">
          {c.emails.map((e, i) => (
            <div key={i} className="flex items-center gap-1.5 text-slate-700 dark:text-slate-300">
              <Mail className="h-3 w-3 shrink-0 text-slate-400" />
              <span className="truncate">{e.address}</span>
            </div>
          ))}
          {c.phones.map((p, i) => (
            <div key={i} className="flex items-center gap-1.5 text-slate-600 dark:text-slate-400">
              <Phone className="h-3 w-3 shrink-0 text-slate-400" />
              <span>{p.number}</span>
            </div>
          ))}
        </div>
      </td>

      <td className="px-4 py-3 align-top">
        <div className="flex flex-col gap-1.5">
          {c.duplicate ? (
            <>
              <span
                className={`inline-flex w-fit items-center gap-1 rounded-full px-2 py-0.5 text-[11px] font-medium ${
                  c.duplicate.source === 'outlook'
                    ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                    : 'bg-amber-50 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                }`}
              >
                <Copy className="h-3 w-3" />
                {c.duplicate.source === 'outlook' ? t.dupeOutlook : t.dupeFile}
              </span>
              <select
                value={c.duplicateAction}
                onChange={(e) => onChangeDuplicateAction(c.id, e.target.value as DuplicateAction)}
                className="w-fit rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
              >
                <option value="skip">{t.actionSkip}</option>
                {c.duplicate.source === 'outlook' && (
                  <option value="update">{t.actionUpdate}</option>
                )}
                <option value="create">{t.actionCreate}</option>
              </select>
            </>
          ) : c.warnings.length > 0 ? (
            <span className="inline-flex w-fit items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
              <AlertTriangle className="h-3 w-3" />
              {t.statusWarning}
            </span>
          ) : (
            <span className="inline-flex w-fit items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
              <CheckCircle2 className="h-3 w-3" />
              {t.statusReady}
            </span>
          )}
        </div>
      </td>

      <td className="px-4 py-3 align-top text-right">
        <div className="inline-flex items-center gap-1">
          <button
            type="button"
            onClick={() => setEditing(c)}
            title={t.edit}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 hover:text-[#0078d4] dark:hover:bg-slate-800 dark:hover:text-[#4cc2ff]"
          >
            <Pencil className="h-4 w-4" />
          </button>
          <button
            type="button"
            onClick={() => onDeleteContact(c.id)}
            title={t.delete}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50"
          >
            <Trash2 className="h-4 w-4" />
          </button>
        </div>
      </td>
    </tr>
  );

  return (
    <div className="mx-auto max-w-6xl space-y-5">
      {/* Top Row */}
      <div className="flex flex-wrap items-center justify-between gap-4">
        <h2 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-slate-100">
          {t.title}
        </h2>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={onAddMoreFiles}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <Plus className="h-3.5 w-3.5" />
            {t.addMoreFiles}
          </button>
          <button
            type="button"
            onClick={onCheckOutlookDuplicates}
            disabled={isCheckingOutlook}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[#0078d4]/30 bg-[#0078d4]/10 px-3.5 py-2 text-xs font-medium text-[#0078d4] hover:bg-[#0078d4]/15 dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10 dark:text-[#4cc2ff]"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${isCheckingOutlook ? 'animate-spin' : ''}`} />
            {isCheckingOutlook ? t.checkingOutlook : t.checkOutlookDupes}
          </button>
          <button
            type="button"
            disabled={stats.selected === 0}
            onClick={onContinueToSave}
            className="inline-flex items-center gap-2 rounded-lg bg-[#0078d4] px-4 py-2 text-xs font-semibold text-white shadow-sm hover:bg-[#106ebe] disabled:opacity-40 dark:bg-[#4cc2ff] dark:text-slate-950"
          >
            {t.nextSave} ({stats.selected})
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Stats Cards */}
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-5">
        {[
          { label: t.statsTotal, value: stats.total, color: 'text-slate-900 dark:text-slate-100' },
          { label: t.statsSelected, value: stats.selected, color: 'text-[#0078d4] dark:text-[#4cc2ff]' },
          { label: t.statsWarnings, value: stats.warnings, color: 'text-amber-600 dark:text-amber-400' },
          { label: t.statsFileDupes, value: stats.fileDupes, color: 'text-amber-600 dark:text-amber-400' },
          { label: t.statsOutlookDupes, value: stats.outlookDupes, color: 'text-blue-600 dark:text-blue-400' },
        ].map((s) => (
          <div
            key={s.label}
            className="rounded-xl border border-slate-200 bg-white px-4 py-3 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
          >
            <div className="text-xs text-slate-500 dark:text-slate-400">{s.label}</div>
            <div className={`mt-1 text-xl font-semibold ${s.color}`}>{s.value}</div>
          </div>
        ))}
      </div>

      {/* Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="relative flex-1 min-w-[240px]">
          <Search className="pointer-events-none absolute top-2.5 left-3 h-4 w-4 text-slate-400" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder={t.searchPlaceholder}
            className="w-full rounded-xl border border-slate-200 bg-white py-2 pr-3 pl-9 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-[#1e222a] dark:text-slate-100 dark:focus:border-[#4cc2ff]"
          />
        </div>

        <div className="flex items-center rounded-xl border border-slate-200 bg-white p-1 dark:border-slate-700 dark:bg-[#1e222a]">
          <button
            type="button"
            onClick={() => setGrouped(false)}
            className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
              !grouped
                ? 'bg-slate-100 text-slate-900 dark:bg-slate-700 dark:text-white'
                : 'text-slate-500 hover:text-slate-800 dark:text-slate-400'
            }`}
          >
            <List className="h-3.5 w-3.5" />
            {t.flatList}
          </button>
          <button
            type="button"
            onClick={() => setGrouped(true)}
            className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
              grouped
                ? 'bg-slate-100 text-slate-900 dark:bg-slate-700 dark:text-white'
                : 'text-slate-500 hover:text-slate-800 dark:text-slate-400'
            }`}
          >
            <Building2 className="h-3.5 w-3.5" />
            {t.groupByCompany}
          </button>
        </div>
      </div>

      {/* Table / Grouped Tables */}
      {filtered.length === 0 ? (
        <div className="rounded-2xl border border-slate-200 bg-white p-12 text-center text-sm text-slate-500 dark:border-slate-800 dark:bg-[#1e222a]">
          {t.empty}
        </div>
      ) : grouped ? (
        <div className="space-y-4">
          {groups.map((group) => (
            <div
              key={group.company}
              className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]"
            >
              <div className="flex items-center justify-between bg-slate-50 px-4 py-2.5 dark:bg-slate-800/60">
                <div className="flex items-center gap-2 text-sm font-semibold text-slate-800 dark:text-slate-200">
                  <Building2 className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
                  <span>{group.company}</span>
                </div>
                <span className="rounded-full bg-white px-2.5 py-0.5 text-xs font-medium text-slate-600 dark:bg-slate-900 dark:text-slate-300">
                  {group.contacts.length}
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left">
                  <tbody>{group.contacts.map(renderRow)}</tbody>
                </table>
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div className="overflow-x-auto">
            <table className="w-full text-left">
              <thead className="bg-slate-50 text-xs font-semibold text-slate-500 dark:bg-slate-800/60 dark:text-slate-400">
                <tr>
                  <th className="w-10 px-4 py-3">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={() => onToggleSelectAll(!allSelected)}
                      className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
                    />
                  </th>
                  <th className="px-4 py-3">{t.colName}</th>
                  <th className="px-4 py-3">{t.colCompany}</th>
                  <th className="px-4 py-3">{t.colContact}</th>
                  <th className="px-4 py-3">{t.colStatus}</th>
                  <th className="px-4 py-3 text-right">{t.colActions}</th>
                </tr>
              </thead>
              <tbody>{filtered.map(renderRow)}</tbody>
            </table>
          </div>
        </div>
      )}

      {editing && (
        <EditDrawer
          contact={editing}
          language={language}
          onClose={() => setEditing(null)}
          onSave={(updated) => {
            onUpdateContact(updated);
            setEditing(null);
          }}
        />
      )}
    </div>
  );
}
