import { useEffect, useState } from 'react';
import {
  detectDuplicates,
  type Contact,
  type DuplicateAction,
  type OutlookExistingContact,
  type OutlookFolder,
} from '@kontakt-import/shared';
import { Header, type WizardStep } from './components/Header';
import { ReviewStep } from './components/ReviewStep';
import { SaveStep } from './components/SaveStep';
import { UploadStep } from './components/UploadStep';
import type { Language } from './i18n';
import {
  createSampleContacts,
  processPastedText,
  processUploadedFiles,
} from './services/fileProcessor';
import {
  createDemoSession,
  fetchExistingOutlookContacts,
  fetchOutlookFolders,
  loginWithMicrosoft,
  type MicrosoftSession,
} from './services/graphClient';

export function App() {
  const [step, setStep] = useState<WizardStep>(1);
  const [language, setLanguage] = useState<Language>('de');
  const [darkMode, setDarkMode] = useState(false);

  const [contacts, setContacts] = useState<Contact[]>([]);
  const [sources, setSources] = useState<
    Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>
  >([]);
  const [notices, setNotices] = useState<string[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);

  // Microsoft Outlook Session & Cache
  const [session, setSession] = useState<MicrosoftSession | null>(null);
  const [folders, setFolders] = useState<OutlookFolder[]>([
    { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
  ]);
  const [outlookContacts, setOutlookContacts] = useState<OutlookExistingContact[]>([]);
  const [isCheckingOutlook, setIsCheckingOutlook] = useState(false);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
  }, [darkMode]);

  const appendContacts = (
    incoming: Contact[],
    newSources: Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>,
    newNotices: string[],
  ) => {
    setContacts((prev) => detectDuplicates([...prev, ...incoming], outlookContacts));
    setSources((prev) => [...prev, ...newSources]);
    if (newNotices.length > 0) {
      setNotices((prev) => [...prev, ...newNotices]);
    }
  };

  const handleFilesSelected = async (files: File[]) => {
    setIsProcessing(true);
    try {
      const batch = await processUploadedFiles(files);
      appendContacts(batch.contacts, batch.sources, batch.notices);
      if (batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      setIsProcessing(false);
    }
  };

  const handlePasteSubmit = async (text: string) => {
    setIsProcessing(true);
    try {
      const batch = await processPastedText(
        text,
        language === 'de' ? 'Zwischenablage' : 'Clipboard',
      );
      appendContacts(batch.contacts, batch.sources, batch.notices);
      if (batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      setIsProcessing(false);
    }
  };

  const handleLoadSamples = () => {
    const samples = createSampleContacts();
    appendContacts(
      samples,
      [
        { name: 'Messekontakte_2026.xlsx', count: 4, mode: 'local' },
        { name: 'Visitenkarte_Becker.jpg', count: 1, mode: 'ai' },
      ],
      [],
    );
    setStep(2);
  };

  const activateSession = async (newSession: MicrosoftSession) => {
    setSession(newSession);
    setIsCheckingOutlook(true);
    try {
      const [loadedFolders, existing] = await Promise.all([
        fetchOutlookFolders(newSession),
        fetchExistingOutlookContacts(newSession),
      ]);
      setFolders(loadedFolders);
      setOutlookContacts(existing);
      setContacts((prev) => detectDuplicates(prev, existing));
    } finally {
      setIsCheckingOutlook(false);
    }
  };

  const handleLoginMicrosoft = async () => {
    const liveSession = await loginWithMicrosoft();
    await activateSession(liveSession);
  };

  const handleLoginDemo = async () => {
    await activateSession(createDemoSession());
  };

  const handleCheckOutlookDuplicates = async () => {
    if (!session) {
      await handleLoginDemo();
      return;
    }
    setIsCheckingOutlook(true);
    try {
      const existing = await fetchExistingOutlookContacts(session);
      setOutlookContacts(existing);
      setContacts((prev) => detectDuplicates(prev, existing));
    } finally {
      setIsCheckingOutlook(false);
    }
  };

  const handleUpdateContact = (updated: Contact) => {
    setContacts((prev) =>
      detectDuplicates(
        prev.map((c) => (c.id === updated.id ? updated : c)),
        outlookContacts,
      ),
    );
  };

  const handleDeleteContact = (id: string) => {
    setContacts((prev) =>
      detectDuplicates(
        prev.filter((c) => c.id !== id),
        outlookContacts,
      ),
    );
  };

  const handleToggleSelect = (id: string) => {
    setContacts((prev) =>
      prev.map((c) => (c.id === id ? { ...c, selected: !c.selected } : c)),
    );
  };

  const handleToggleSelectAll = (selected: boolean) => {
    setContacts((prev) => prev.map((c) => ({ ...c, selected })));
  };

  const handleChangeDuplicateAction = (id: string, duplicateAction: DuplicateAction) => {
    setContacts((prev) =>
      prev.map((c) => (c.id === id ? { ...c, duplicateAction } : c)),
    );
  };

  const handleStartNew = () => {
    setContacts([]);
    setSources([]);
    setNotices([]);
    setStep(1);
  };

  return (
    <div className="min-h-screen bg-[#f5f7fa] text-slate-900 transition-colors dark:bg-[#14171c] dark:text-slate-100">
      <Header
        step={step}
        onSelectStep={setStep}
        hasContacts={contacts.length > 0}
        language={language}
        onToggleLanguage={() => setLanguage((l) => (l === 'de' ? 'en' : 'de'))}
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode((d) => !d)}
        session={session}
        onDisconnect={() => {
          setSession(null);
          setOutlookContacts([]);
          setContacts((prev) => detectDuplicates(prev, []));
        }}
      />

      <main className="px-6 py-8">
        {step === 1 && (
          <UploadStep
            language={language}
            isProcessing={isProcessing}
            contactCount={contacts.length}
            sources={sources}
            notices={notices}
            onFilesSelected={handleFilesSelected}
            onPasteSubmit={handlePasteSubmit}
            onLoadSamples={handleLoadSamples}
            onContinue={() => setStep(2)}
          />
        )}

        {step === 2 && (
          <ReviewStep
            contacts={contacts}
            language={language}
            isCheckingOutlook={isCheckingOutlook}
            onUpdateContact={handleUpdateContact}
            onDeleteContact={handleDeleteContact}
            onToggleSelect={handleToggleSelect}
            onToggleSelectAll={handleToggleSelectAll}
            onChangeDuplicateAction={handleChangeDuplicateAction}
            onCheckOutlookDuplicates={handleCheckOutlookDuplicates}
            onAddMoreFiles={() => setStep(1)}
            onContinueToSave={() => setStep(3)}
          />
        )}

        {step === 3 && (
          <SaveStep
            contacts={contacts}
            language={language}
            session={session}
            folders={folders}
            onLoginMicrosoft={handleLoginMicrosoft}
            onLoginDemo={handleLoginDemo}
            onBack={() => setStep(2)}
            onStartNew={handleStartNew}
          />
        )}
      </main>
    </div>
  );
}
export default App;
