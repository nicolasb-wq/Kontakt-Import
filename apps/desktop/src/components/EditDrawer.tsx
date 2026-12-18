import { useState } from 'react';
import { Plus, Trash2, X } from 'lucide-react';
import {
  computeDisplayName,
  validateContact,
  type AddressType,
  type Contact,
  type PhoneType,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';

interface EditDrawerProps {
  contact: Contact;
  language: Language;
  onClose: () => void;
  onSave: (updated: Contact) => void;
}

export function EditDrawer({ contact, language, onClose, onSave }: EditDrawerProps) {
  const t = translations[language].drawer;
  const [draft, setDraft] = useState<Contact>(() => structuredClone(contact));
  const [categoriesText, setCategoriesText] = useState(contact.categories.join(', '));

  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanedEmails = draft.emails.filter((em) => em.address.trim());
    const cleanedPhones = draft.phones.filter((ph) => ph.number.trim());
    const cleanedAddresses = draft.addresses.filter(
      (a) => a.street?.trim() || a.postalCode?.trim() || a.city?.trim() || a.country?.trim(),
    );
    const categories = categoriesText
      .split(',')
      .map((c) => c.trim())
      .filter(Boolean);

    const updated: Contact = {
      ...draft,
      emails: cleanedEmails,
      phones: cleanedPhones,
      addresses: cleanedAddresses,
      categories,
      displayName: computeDisplayName(
        draft.firstName,
        draft.lastName,
        draft.company,
        cleanedEmails[0]?.address,
      ),
    };
    updated.warnings = validateContact(updated);
    onSave(updated);
  };

  const inputClass =
    'w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-sm text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100 dark:focus:border-[#4cc2ff]';
  const labelClass = 'mb-1 block text-xs font-medium text-slate-600 dark:text-slate-400';

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-black/40 backdrop-blur-[2px]">
      <form
        onSubmit={handleSave}
        className="flex h-full w-full max-w-xl flex-col bg-white shadow-2xl dark:bg-[#1e222a]"
      >
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <h3 className="text-base font-semibold text-slate-900 dark:text-slate-100">{t.title}</h3>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-6 overflow-y-auto px-6 py-5">
          {/* Name */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionName}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className={labelClass}>{t.titleField}</label>
                <input
                  className={inputClass}
                  value={draft.title ?? ''}
                  onChange={(e) => setDraft({ ...draft, title: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.firstName}</label>
                <input
                  className={inputClass}
                  value={draft.firstName}
                  onChange={(e) => setDraft({ ...draft, firstName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.middleName}</label>
                <input
                  className={inputClass}
                  value={draft.middleName ?? ''}
                  onChange={(e) => setDraft({ ...draft, middleName: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.lastName}</label>
                <input
                  className={inputClass}
                  value={draft.lastName}
                  onChange={(e) => setDraft({ ...draft, lastName: e.target.value })}
                />
              </div>
            </div>
          </section>

          {/* Organisation */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionOrg}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div className="col-span-2">
                <label className={labelClass}>{t.company}</label>
                <input
                  className={inputClass}
                  value={draft.company ?? ''}
                  onChange={(e) => setDraft({ ...draft, company: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.jobTitle}</label>
                <input
                  className={inputClass}
                  value={draft.jobTitle ?? ''}
                  onChange={(e) => setDraft({ ...draft, jobTitle: e.target.value })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.department}</label>
                <input
                  className={inputClass}
                  value={draft.department ?? ''}
                  onChange={(e) => setDraft({ ...draft, department: e.target.value })}
                />
              </div>
            </div>
          </section>

          {/* Emails & Phones */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionComm}
            </h4>

            <div className="space-y-2">
              <label className={labelClass}>{t.emails}</label>
              {draft.emails.map((em, idx) => (
                <div key={idx} className="flex gap-2">
                  <input
                    type="email"
                    className={inputClass}
                    value={em.address}
                    onChange={(e) => {
                      const next = [...draft.emails];
                      next[idx] = { ...em, address: e.target.value };
                      setDraft({ ...draft, emails: next });
                    }}
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        emails: draft.emails.filter((_, i) => i !== idx),
                      })
                    }
                    className="rounded-lg border border-slate-200 p-2 text-slate-500 hover:text-red-600 dark:border-slate-700"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={() =>
                  setDraft({ ...draft, emails: [...draft.emails, { address: '' }] })
                }
                className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
              >
                <Plus className="h-3.5 w-3.5" /> {t.addEmail}
              </button>
            </div>

            <div className="space-y-2 pt-2">
              <label className={labelClass}>{t.phones}</label>
              {draft.phones.map((ph, idx) => (
                <div key={idx} className="flex gap-2">
                  <select
                    className="w-36 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-sm dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    value={ph.type}
                    onChange={(e) => {
                      const next = [...draft.phones];
                      next[idx] = { ...ph, type: e.target.value as PhoneType };
                      setDraft({ ...draft, phones: next });
                    }}
                  >
                    <option value="mobile">{t.phoneMobile}</option>
                    <option value="business">{t.phoneBusiness}</option>
                    <option value="home">{t.phoneHome}</option>
                    <option value="other">{t.phoneOther}</option>
                  </select>
                  <input
                    className={inputClass}
                    value={ph.number}
                    onChange={(e) => {
                      const next = [...draft.phones];
                      next[idx] = { ...ph, number: e.target.value };
                      setDraft({ ...draft, phones: next });
                    }}
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        phones: draft.phones.filter((_, i) => i !== idx),
                      })
                    }
                    className="rounded-lg border border-slate-200 p-2 text-slate-500 hover:text-red-600 dark:border-slate-700"
                  >
                    <Trash2 className="h-4 w-4" />
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={() =>
                  setDraft({
                    ...draft,
                    phones: [...draft.phones, { number: '', type: 'mobile' }],
                  })
                }
                className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
              >
                <Plus className="h-3.5 w-3.5" /> {t.addPhone}
              </button>
            </div>
          </section>

          {/* Addresses */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionAddress}
            </h4>
            {draft.addresses.map((addr, idx) => (
              <div
                key={idx}
                className="space-y-2 rounded-xl border border-slate-200 p-3 dark:border-slate-700"
              >
                <div className="flex items-center justify-between">
                  <select
                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                    value={addr.type}
                    onChange={(e) => {
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, type: e.target.value as AddressType };
                      setDraft({ ...draft, addresses: next });
                    }}
                  >
                    <option value="business">{t.phoneBusiness}</option>
                    <option value="home">{t.phoneHome}</option>
                    <option value="other">{t.phoneOther}</option>
                  </select>
                  <button
                    type="button"
                    onClick={() =>
                      setDraft({
                        ...draft,
                        addresses: draft.addresses.filter((_, i) => i !== idx),
                      })
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
                <input
                  placeholder={t.street}
                  className={inputClass}
                  value={addr.street ?? ''}
                  onChange={(e) => {
                    const next = [...draft.addresses];
                    next[idx] = { ...addr, street: e.target.value };
                    setDraft({ ...draft, addresses: next });
                  }}
                />
                <div className="grid grid-cols-3 gap-2">
                  <input
                    placeholder={t.postalCode}
                    className={inputClass}
                    value={addr.postalCode ?? ''}
                    onChange={(e) => {
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, postalCode: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                  <input
                    placeholder={t.city}
                    className={`col-span-2 ${inputClass}`}
                    value={addr.city ?? ''}
                    onChange={(e) => {
                      const next = [...draft.addresses];
                      next[idx] = { ...addr, city: e.target.value };
                      setDraft({ ...draft, addresses: next });
                    }}
                  />
                </div>
                <input
                  placeholder={t.country}
                  className={inputClass}
                  value={addr.country ?? ''}
                  onChange={(e) => {
                    const next = [...draft.addresses];
                    next[idx] = { ...addr, country: e.target.value };
                    setDraft({ ...draft, addresses: next });
                  }}
                />
              </div>
            ))}
            <button
              type="button"
              onClick={() =>
                setDraft({
                  ...draft,
                  addresses: [...draft.addresses, { type: 'business' }],
                })
              }
              className="inline-flex items-center gap-1 text-xs font-medium text-[#0078d4] hover:underline dark:text-[#4cc2ff]"
            >
              <Plus className="h-3.5 w-3.5" /> {t.addAddress}
            </button>
          </section>

          {/* Extended Outlook Fields */}
          <section className="space-y-3">
            <h4 className="text-xs font-semibold tracking-wider text-slate-500 uppercase">
              {t.sectionExtra}
            </h4>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className={labelClass}>{t.birthday}</label>
                <input
                  type="date"
                  className={inputClass}
                  value={draft.birthday ?? ''}
                  onChange={(e) => setDraft({ ...draft, birthday: e.target.value || undefined })}
                />
              </div>
              <div>
                <label className={labelClass}>{t.website}</label>
                <input
                  className={inputClass}
                  value={draft.website ?? ''}
                  onChange={(e) => setDraft({ ...draft, website: e.target.value })}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.photoUrl}</label>
                <input
                  className={inputClass}
                  placeholder="https://..."
                  value={draft.photoUrl ?? ''}
                  onChange={(e) => setDraft({ ...draft, photoUrl: e.target.value || undefined })}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.categories}</label>
                <input
                  className={inputClass}
                  value={categoriesText}
                  onChange={(e) => setCategoriesText(e.target.value)}
                />
              </div>
              <div className="col-span-2">
                <label className={labelClass}>{t.notes}</label>
                <textarea
                  rows={3}
                  className={inputClass}
                  value={draft.notes ?? ''}
                  onChange={(e) => setDraft({ ...draft, notes: e.target.value })}
                />
              </div>
            </div>
          </section>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200 px-6 py-4 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
          >
            {t.cancel}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-[#0078d4] px-4 py-2 text-sm font-semibold text-white hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950"
          >
            {t.save}
          </button>
        </div>
      </form>
    </div>
  );
}
