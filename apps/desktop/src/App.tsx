import { useEffect, useRef, useState } from 'react';
import {
  detectDuplicates,
  isJunkContact,
  reapplyCountryCode,
  type Contact,
  type DuplicateAction,
  type ImportHistoryEntry,
  type OutlookExistingContact,
  type OutlookFolder,
  type TabularInspection,
} from '@kontakt-import/shared';
import { ColumnMappingModal } from './components/ColumnMappingModal';
import { Header, type HeaderUpdateState, type WizardStep } from './components/Header';
import { HistoryModal } from './components/HistoryModal';
import { OutlookConnectModal } from './components/OutlookConnectModal';
import { ReviewStep } from './components/ReviewStep';
import { SaveStep } from './components/SaveStep';
import { UploadStep } from './components/UploadStep';
import type { Language } from './i18n';
import {
  createSampleContacts,
  processPastedText,
  processUploadedFiles,
  type ScanProgress,
} from './services/fileProcessor';
import {
  connectLocalWindowsOutlook,
  createDemoSession,
  createOutlookFolder,
  fetchExistingOutlookContacts,
  fetchOutlookFolders,
  loginWithEmailPassword,
  loginWithMicrosoft,
  type EmailPasswordCredentials,
  type MicrosoftSession,
} from './services/graphClient';
import { loadImportHistory, saveImportHistory } from './services/historyStore';

export function App() {
  const [step, setStep] = useState<WizardStep>(1);
  const [language, setLanguage] = useState<Language>('de');
  const [darkMode, setDarkMode] = useState(false);

  const [contacts, setContacts] = useState<Contact[]>([]);
  const [pendingTables, setPendingTables] = useState<TabularInspection[]>([]);
  const [queuedFiles, setQueuedFiles] = useState<File[]>([]);
  const [passwordsByFile, setPasswordsByFile] = useState<Record<string, string>>({});
  const [scanProgress, setScanProgress] = useState<ScanProgress | null>(null);
  const scanAbortRef = useRef<AbortController | null>(null);
  const [sources, setSources] = useState<
    Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>
  >([]);
  const [notices, setNotices] = useState<string[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [defaultCountryCode, setDefaultCountryCode] = useState('');

  // Microsoft Outlook Session & Cache
  const [session, setSession] = useState<MicrosoftSession | null>(null);
  const [folders, setFolders] = useState<OutlookFolder[]>([
    { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
  ]);
  const [outlookContacts, setOutlookContacts] = useState<OutlookExistingContact[]>([]);
  const [isCheckingOutlook, setIsCheckingOutlook] = useState(false);

  // Persistent History, Connect Modal & Updates
  const [history, setHistory] = useState<ImportHistoryEntry[]>([]);
  const [showHistoryModal, setShowHistoryModal] = useState(false);
  const [showConnectModal, setShowConnectModal] = useState(false);
  const [appVersion, setAppVersion] = useState('1.2.1');
  const [updateState, setUpdateState] = useState<HeaderUpdateState | null>(null);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
  }, [darkMode]);

  useEffect(() => {
    loadImportHistory().then(setHistory).catch(() => {});
    window.kontaktDesktop?.getAppVersion?.().then((v) => {
      if (v) setAppVersion(v);
    }).catch(() => {});
    if (window.kontaktDesktop?.onUpdateStatus) {
      return window.kontaktDesktop.onUpdateStatus((payload) => {
        setUpdateState(payload);
      });
    }
    return undefined;
  }, []);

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

  const handleQueueFiles = (files: File[]) => {
    setQueuedFiles((prev) => [...prev, ...files]);
  };

  const handleRemoveQueuedFile = (index: number) => {
    setQueuedFiles((prev) => prev.filter((_, idx) => idx !== index));
  };

  const handleClearQueue = () => {
    setQueuedFiles([]);
  };

  const handleChangeFilePassword = (fileName: string, password: string) => {
    setPasswordsByFile((prev) => ({ ...prev, [fileName]: password }));
  };

  const handleStartScan = async () => {
    if (queuedFiles.length === 0 || isProcessing) return;
    const filesToScan = [...queuedFiles];
    const controller = new AbortController();
    scanAbortRef.current = controller;

    setIsProcessing(true);
    setScanProgress({ current: 1, total: filesToScan.length, currentFile: filesToScan[0].name });
    try {
      const batch = await processUploadedFiles(filesToScan, defaultCountryCode, {
        signal: controller.signal,
        passwordsByFile,
        onProgress: setScanProgress,
      });
      appendContacts(batch.contacts, batch.sources, batch.notices);
      setQueuedFiles((prev) => prev.slice(batch.processedCount));
      if (batch.pendingTables.length > 0) {
        setPendingTables((prev) => [...prev, ...batch.pendingTables]);
      } else if (!batch.aborted && batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      scanAbortRef.current = null;
      setScanProgress(null);
      setIsProcessing(false);
    }
  };

  const handleStopScan = () => {
    scanAbortRef.current?.abort();
  };

  const handlePickFolder = async () => {
    if (!window.kontaktDesktop?.pickFolderFiles) return;
    const picked = await window.kontaktDesktop.pickFolderFiles();
    if (picked.length === 0) return;
    const files = picked.map(
      (item) =>
        new File([new Uint8Array(item.bytes)], item.name, {
          type: item.mimeType || 'application/octet-stream',
        }),
    );
    handleQueueFiles(files);
  };

  const handleImportKeepOpen = (mappedContacts: Contact[], sourceLabel: string) => {
    appendContacts(mappedContacts, [{ name: sourceLabel, count: mappedContacts.length, mode: 'local' }], []);
  };

  const handleConfirmMapping = (mappedContacts: Contact[], sourceLabel: string) => {
    appendContacts(mappedContacts, [{ name: sourceLabel, count: mappedContacts.length, mode: 'local' }], []);
    setPendingTables((prev) => {
      const remaining = prev.slice(1);
      if (remaining.length === 0 && (contacts.length > 0 || mappedContacts.length > 0)) {
        setStep(2);
      }
      return remaining;
    });
  };

  const handleCancelMapping = () => {
    setPendingTables((prev) => {
      const remaining = prev.slice(1);
      if (remaining.length === 0 && contacts.length > 0) {
        setStep(2);
      }
      return remaining;
    });
  };

  const handlePasteSubmit = async (text: string) => {
    const controller = new AbortController();
    scanAbortRef.current = controller;
    setIsProcessing(true);
    try {
      const batch = await processPastedText(
        text,
        language === 'de' ? 'Zwischenablage' : 'Clipboard',
        defaultCountryCode,
        controller.signal,
      );
      appendContacts(batch.contacts, batch.sources, batch.notices);
      if (!batch.aborted && batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      scanAbortRef.current = null;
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

  const activateSession = async (newSession: MicrosoftSession): Promise<MicrosoftSession> => {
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
      return newSession;
    } finally {
      setIsCheckingOutlook(false);
    }
  };

  const handleLoginMicrosoft = async (
    clientId?: string,
    tenantId?: string,
    loginHint?: string,
  ) => {
    const liveSession = await loginWithMicrosoft(clientId, tenantId, loginHint);
    await activateSession(liveSession);
  };

  const handleLoginEmailPassword = async (creds: EmailPasswordCredentials) => {
    const emailSession = await loginWithEmailPassword(creds);
    setSession(emailSession);
    setFolders([{ id: 'default', displayName: 'E-Mail-Versand (.vcf)', isDefault: true }]);
    setOutlookContacts([]);
  };

  const handleLoginLocalOutlook = async () => {
    const localSession = await connectLocalWindowsOutlook();
    await activateSession(localSession);
  };

  const handleLoginDemo = async () => activateSession(createDemoSession());

  const handleCheckUpdates = async () => {
    if (!window.kontaktDesktop?.checkForUpdates) return;
    setUpdateState({ status: 'checking' });
    try {
      const res = await window.kontaktDesktop.checkForUpdates();
      if (res) {
        setUpdateState({
          status: res.status,
          version: res.version,
          currentVersion: res.currentVersion,
          message: res.message,
        });
      }
    } catch (err) {
      setUpdateState({
        status: 'error',
        message: err instanceof Error ? err.message : String(err),
      });
    }
  };

  const handleInstallUpdate = () => {
    window.kontaktDesktop?.installUpdateNow?.();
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

  const handleCreateFolder = async (name: string): Promise<OutlookFolder> => {
    const activeSession = session ?? (await handleLoginDemo());
    const created = await createOutlookFolder(activeSession, name);
    setFolders((prev) => [...prev, created]);
    return created;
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

  const handleBulkSkipFileDuplicates = () => {
    setContacts((prev) =>
      prev.map((c) =>
        c.duplicate?.source === 'file' ? { ...c, duplicateAction: 'skip' } : c,
      ),
    );
  };

  const handleBulkMergeOutlookDuplicates = () => {
    setContacts((prev) =>
      prev.map((c) =>
        c.duplicate?.source === 'outlook' ? { ...c, duplicateAction: 'update' } : c,
      ),
    );
  };

  const handleBulkDeselectJunk = () => {
    setContacts((prev) =>
      prev.map((c) => (isJunkContact(c) ? { ...c, selected: false } : c)),
    );
  };

  const handleBulkAddCategory = (category: string) => {
    setContacts((prev) =>
      prev.map((c) =>
        c.selected
          ? {
              ...c,
              categories: Array.from(new Set([...c.categories, category])),
            }
          : c,
      ),
    );
  };

  const handleChangeDefaultCountryCode = (code: string) => {
    setDefaultCountryCode(code);
    if (code) {
      setContacts((prev) =>
        detectDuplicates(reapplyCountryCode(prev, code), outlookContacts),
      );
    }
  };

  const handleSyncCompleted = (entry: ImportHistoryEntry) => {
    setHistory((prev) => {
      const next = [entry, ...prev];
      saveImportHistory(next);
      return next;
    });
  };

  const handleMarkUndone = (entryId: string) => {
    setHistory((prev) => {
      const next = prev.map((e) => (e.id === entryId ? { ...e, undone: true } : e));
      saveImportHistory(next);
      return next;
    });
  };

  const handleStartNew = () => {
    scanAbortRef.current?.abort();
    setContacts([]);
    setPendingTables([]);
    setQueuedFiles([]);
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
        onOpenConnectModal={() => setShowConnectModal(true)}
        onDisconnect={() => {
          setSession(null);
          setOutlookContacts([]);
          setContacts((prev) => detectDuplicates(prev, []));
        }}
        historyCount={history.length}
        onOpenHistory={() => setShowHistoryModal(true)}
        appVersion={appVersion}
        updateState={updateState}
        onCheckUpdates={handleCheckUpdates}
        onInstallUpdate={handleInstallUpdate}
      />

      <main className="px-6 py-8">
        {step === 1 && (
          <UploadStep
            language={language}
            isProcessing={isProcessing}
            contactCount={contacts.length}
            sources={sources}
            notices={notices}
            queuedFiles={queuedFiles}
            passwordsByFile={passwordsByFile}
            scanProgress={scanProgress}
            onQueueFiles={handleQueueFiles}
            onRemoveQueuedFile={handleRemoveQueuedFile}
            onClearQueue={handleClearQueue}
            onChangeFilePassword={handleChangeFilePassword}
            onStartScan={handleStartScan}
            onStopScan={handleStopScan}
            onPickFolder={handlePickFolder}
            onPasteSubmit={handlePasteSubmit}
            onLoadSamples={handleLoadSamples}
            onContinue={() => setStep(2)}
          />
        )}

        {step === 2 && (
          <ReviewStep
            contacts={contacts}
            outlookContacts={outlookContacts}
            language={language}
            defaultCountryCode={defaultCountryCode}
            isCheckingOutlook={isCheckingOutlook}
            onUpdateContact={handleUpdateContact}
            onDeleteContact={handleDeleteContact}
            onToggleSelect={handleToggleSelect}
            onToggleSelectAll={handleToggleSelectAll}
            onChangeDuplicateAction={handleChangeDuplicateAction}
            onBulkSkipFileDuplicates={handleBulkSkipFileDuplicates}
            onBulkMergeOutlookDuplicates={handleBulkMergeOutlookDuplicates}
            onBulkDeselectJunk={handleBulkDeselectJunk}
            onBulkAddCategory={handleBulkAddCategory}
            onChangeDefaultCountryCode={handleChangeDefaultCountryCode}
            onCheckOutlookDuplicates={handleCheckOutlookDuplicates}
            onAddMoreFiles={() => setStep(1)}
            onContinueToSave={() => setStep(3)}
          />
        )}

        {step === 3 && (
          <SaveStep
            contacts={contacts}
            outlookContacts={outlookContacts}
            language={language}
            session={session}
            folders={folders}
            onOpenConnectModal={() => setShowConnectModal(true)}
            onLoginLocalOutlook={handleLoginLocalOutlook}
            onLoginDemo={async () => {
              await handleLoginDemo();
            }}
            onCreateFolder={handleCreateFolder}
            onSyncCompleted={handleSyncCompleted}
            onSyncUndone={handleMarkUndone}
            onBack={() => setStep(2)}
            onStartNew={handleStartNew}
          />
        )}
      </main>

      {pendingTables[0] && (
        <ColumnMappingModal
          inspection={pendingTables[0]}
          language={language}
          defaultCountryCode={defaultCountryCode}
          onCancel={handleCancelMapping}
          onImportKeepOpen={handleImportKeepOpen}
          onConfirm={handleConfirmMapping}
        />
      )}

      {showHistoryModal && (
        <HistoryModal
          language={language}
          session={session}
          history={history}
          onEnsureDemoSession={handleLoginDemo}
          onMarkUndone={handleMarkUndone}
          onClose={() => setShowHistoryModal(false)}
        />
      )}

      {showConnectModal && (
        <OutlookConnectModal
          language={language}
          onLoginMicrosoft={handleLoginMicrosoft}
          onLoginEmailPassword={handleLoginEmailPassword}
          onLoginLocalOutlook={handleLoginLocalOutlook}
          onLoginDemo={async () => {
            await handleLoginDemo();
          }}
          onClose={() => setShowConnectModal(false)}
        />
      )}
    </div>
  );
}
export default App;
