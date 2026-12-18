import {
  AlertTriangle,
  Building2,
  Cake,
  CheckCircle2,
  Copy,
  GitMerge,
  Globe,
  Mail,
  MapPin,
  Pencil,
  Phone,
  Trash2,
} from 'lucide-react';
import type { Contact, DuplicateAction } from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

interface ContactCardGridProps {
  contacts: Contact[];
  language: Language;
  onToggleSelect: (id: string) => void;
  onEdit: (contact: Contact) => void;
  onDelete: (id: string) => void;
  onChangeDuplicateAction: (id: string, action: DuplicateAction) => void;
  onPreviewMerge?: (contact: Contact) => void;
}

function getInitials(c: Contact): string {
  const a = c.firstName.trim()[0] || c.displayName.trim()[0] || '?';
  const b = c.lastName.trim()[0] || '';
  return `${a}${b}`.toUpperCase();
}

export function ContactCardGrid({
  contacts,
  language,
  onToggleSelect,
  onEdit,
  onDelete,
  onChangeDuplicateAction,
  onPreviewMerge,
}: ContactCardGridProps) {
  const t = translations[language].review;

  return (
    <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
      {contacts.map((c) => {
        const avatarSrc = c.photoBase64 || c.photoUrl;
        return (
          <div
            key={c.id}
            className={`flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-4 shadow-2xs transition-all dark:border-slate-800 dark:bg-[#1e222a] ${
              !c.selected ? 'opacity-55' : ''
            }`}
          >
            <div>
              {/* Card Top */}
              <div className="flex items-start justify-between gap-2">
                <div className="flex items-center gap-3">
                  <input
                    type="checkbox"
                    checked={c.selected}
                    onChange={() => onToggleSelect(c.id)}
                    className="h-4 w-4 rounded border-slate-300 accent-[#0078d4]"
                  />
                  {avatarSrc ? (
                    <img
                      src={avatarSrc}
                      alt={c.displayName}
                      className="h-11 w-11 rounded-full object-cover ring-1 ring-slate-200 dark:ring-slate-700"
                    />
                  ) : (
                    <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-full bg-[#0078d4]/15 text-sm font-semibold text-[#0078d4] dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
                      {getInitials(c)}
                    </div>
                  )}
                  <div className="min-w-0">
                    <h4 className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100">
                      {c.title ? `${c.title} ` : ''}
                      {c.displayName}
                    </h4>
                    {(c.jobTitle || c.company) && (
                      <p className="truncate text-xs text-slate-500 dark:text-slate-400">
                        {[c.jobTitle, c.company].filter(Boolean).join(' · ')}
                      </p>
                    )}
                  </div>
                </div>

                <div className="flex items-center gap-0.5">
                  <button
                    type="button"
                    onClick={() => onEdit(c)}
                    title={t.edit}
                    className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-[#0078d4] dark:hover:bg-slate-800"
                  >
                    <Pencil className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onDelete(c.id)}
                    title={t.delete}
                    className="rounded-lg p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              {/* Contact Fields */}
              <div className="mt-3.5 space-y-1.5 text-xs text-slate-600 dark:text-slate-300">
                {c.company && (
                  <div className="flex items-center gap-2">
                    <Building2 className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">
                      {c.company}
                      {c.department ? ` (${c.department})` : ''}
                    </span>
                  </div>
                )}
                {c.emails.map((e, idx) => (
                  <div key={idx} className="flex items-center gap-2">
                    <Mail className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">{e.address}</span>
                  </div>
                ))}
                {c.phones.map((p, idx) => (
                  <div key={idx} className="flex items-center gap-2">
                    <Phone className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span>{p.number}</span>
                    <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] text-slate-500 uppercase dark:bg-slate-800 dark:text-slate-400">
                      {p.type}
                    </span>
                  </div>
                ))}
                {c.addresses[0] && (
                  <div className="flex items-start gap-2">
                    <MapPin className="mt-0.5 h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="line-clamp-2">
                      {[
                        c.addresses[0].street,
                        [c.addresses[0].postalCode, c.addresses[0].city].filter(Boolean).join(' '),
                        c.addresses[0].country,
                      ]
                        .filter(Boolean)
                        .join(', ')}
                    </span>
                  </div>
                )}
                {c.birthday && (
                  <div className="flex items-center gap-2">
                    <Cake className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span>{c.birthday}</span>
                  </div>
                )}
                {c.website && (
                  <div className="flex items-center gap-2">
                    <Globe className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                    <span className="truncate">{c.website}</span>
                  </div>
                )}
              </div>

              {c.categories.length > 0 && (
                <div className="mt-3 flex flex-wrap gap-1">
                  {c.categories.map((cat) => (
                    <span
                      key={cat}
                      className="rounded-md bg-slate-100 px-2 py-0.5 text-[10px] font-medium text-slate-600 dark:bg-slate-800 dark:text-slate-300"
                    >
                      {cat}
                    </span>
                  ))}
                </div>
              )}
            </div>

            {/* Footer Status & Duplicate */}
            <div className="mt-4 flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3 dark:border-slate-800">
              {c.duplicate ? (
                <div className="flex w-full flex-wrap items-center justify-between gap-2">
                  <span
                    className={`inline-flex items-center gap-1 rounded-full px-2 py-0.5 text-[11px] font-medium ${
                      c.duplicate.source === 'outlook'
                        ? 'bg-blue-50 text-blue-700 dark:bg-blue-950/60 dark:text-blue-300'
                        : 'bg-amber-50 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                    }`}
                  >
                    <Copy className="h-3 w-3" />
                    {c.duplicate.source === 'outlook' ? t.dupeOutlook : t.dupeFile}
                  </span>
                  <div className="flex items-center gap-1">
                    {c.duplicate.source === 'outlook' && onPreviewMerge && (
                      <button
                        type="button"
                        onClick={() => onPreviewMerge(c)}
                        className="inline-flex items-center gap-1 rounded-md border border-blue-200 px-2 py-1 text-[11px] font-medium text-blue-700 hover:bg-blue-50 dark:border-blue-900 dark:text-blue-300"
                      >
                        <GitMerge className="h-3 w-3" />
                        {t.mergePreviewBtn}
                      </button>
                    )}
                    <select
                      value={c.duplicateAction}
                      onChange={(e) =>
                        onChangeDuplicateAction(c.id, e.target.value as DuplicateAction)
                      }
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                    >
                      <option value="skip">{t.actionSkip}</option>
                      {c.duplicate.source === 'outlook' && (
                        <option value="update">{t.actionUpdate}</option>
                      )}
                      <option value="create">{t.actionCreate}</option>
                    </select>
                  </div>
                </div>
              ) : c.warnings.length > 0 ? (
                <span className="inline-flex items-center gap-1 rounded-full bg-amber-50 px-2 py-0.5 text-[11px] font-medium text-amber-800 dark:bg-amber-950/60 dark:text-amber-300">
                  <AlertTriangle className="h-3 w-3" />
                  {t.statusWarning}
                </span>
              ) : (
                <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                  <CheckCircle2 className="h-3 w-3" />
                  {t.statusReady}
                </span>
              )}
              <span className="text-[10px] text-slate-400">{c.sourceFile}</span>
            </div>
          </div>
        );
      })}
    </div>
  );
}
