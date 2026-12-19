/**
 * @file App.tsx
 * @description Wurzelkomponente der Desktop- und Web-Anwendung für den 3-Schritt-Assistenten
 * (1. Hochladen -> 2. Sortieren & Prüfen -> 3. In Outlook speichern).
 * Koordiniert Upload-Warteschlange, interaktive Tabellen-Mapping-Dialoge, Duplikatabgleich gegen Outlook,
 * Benutzer-Sitzungen (Microsoft Graph, lokales Outlook COM, SMTP, Demo), Auto-Updates sowie
 * Import-Verlauf & 1-Klick-Undo. Verbindet alle Teilkomponenten unter `src/components/` mit den
 * Services `fileProcessor.ts`, `graphClient.ts`, `historyStore.ts` und `@kontakt-import/shared`.
 */

import { useEffect, useRef, useState } from 'react';
import { AlertCircle, Loader2, X } from 'lucide-react';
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
import { GuidedCoachBanner } from './components/GuidedCoachBanner';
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
  clearPersistedSession,
  connectLocalWindowsOutlook,
  createDemoSession,
  createOutlookFolder,
  fetchExistingOutlookContacts,
  fetchOutlookFolders,
  loginWithEmailPassword,
  loginWithMicrosoft,
  restorePersistedSession,
  savePersistedSession,
  type EmailPasswordCredentials,
  type MicrosoftSession,
} from './services/graphClient';
import { loadImportHistory, saveImportHistory } from './services/historyStore';

/** `localStorage`-Schlüssel zum Merken des gewählten Bedienmodus (`true` = Geführter Einfach-Modus, `false` = Profi-Ansicht). */
const GUIDED_MODE_KEY = 'kontakt_import_guided_mode_v1';

/**
 * Zentrale React-Anwendungskomponente für Kontakt-Import.
 * Hält den globalen Anwendungszustand über alle drei Assistentenschritte hinweg
 * und reicht gezielte Callback-Handler an `Header`, `GuidedCoachBanner`, `UploadStep`, `ReviewStep`, `SaveStep` und Modale durch.
 */
export function App() {
  // Navigation & globale Darstellung (aktueller Assistentenschritt, UI-Sprache, Dark Mode, Einfach-/Profi-Modus)
  const [step, setStep] = useState<WizardStep>(1);
  const [language, setLanguage] = useState<Language>('de');
  const [darkMode, setDarkMode] = useState(false);
  const [guidedMode, setGuidedMode] = useState<boolean>(() => {
    // Gespeicherte Nutzereinstellung laden; standardmäßig im besonders einfachen Geführten Modus starten
    try {
      const saved = localStorage.getItem(GUIDED_MODE_KEY);
      if (saved === 'false') return false;
    } catch {
      // localStorage optional
    }
    return true;
  });

  // Import-Pipeline: eingelesene Kontakte, offene Tabellen-Inspections, Datei-Warteschlange & Scan-Status
  const [contacts, setContacts] = useState<Contact[]>([]);
  const [pendingTables, setPendingTables] = useState<TabularInspection[]>([]);
  const [queuedFiles, setQueuedFiles] = useState<File[]>([]);
  const [passwordsByFile, setPasswordsByFile] = useState<Record<string, string>>({});
  const [scanProgress, setScanProgress] = useState<ScanProgress | null>(null);
  /** Abbruch-Controller für laufende Datei- oder Text-Scans (verbunden mit dem Stop-Button in `UploadStep`). */
  const scanAbortRef = useRef<AbortController | null>(null);
  /** Generationszähler verhindert, dass abgebrochene/überholte Scans nach "Neu starten" State überschreiben. */
  const scanGenerationRef = useRef(0);
  const [sources, setSources] = useState<
    Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>
  >([]);
  const [notices, setNotices] = useState<string[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [defaultCountryCode, setDefaultCountryCode] = useState('');

  // Microsoft Outlook Session, verfügbare Zielordner & Bestandskontakte für Duplikatabgleich
  const [session, setSession] = useState<MicrosoftSession | null>(null);
  const [folders, setFolders] = useState<OutlookFolder[]>([
    { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
  ]);
  const [outlookContacts, setOutlookContacts] = useState<OutlookExistingContact[]>([]);
  const [isCheckingOutlook, setIsCheckingOutlook] = useState(false);

  // Persistenter Import-Verlauf, Dialog-Sichtbarkeit & Electron-Auto-Updater-Status
  const [history, setHistory] = useState<ImportHistoryEntry[]>([]);
  const [showHistoryModal, setShowHistoryModal] = useState(false);
  const [showConnectModal, setShowConnectModal] = useState(false);
  const [appVersion, setAppVersion] = useState('1.4.0');
  const [updateState, setUpdateState] = useState<HeaderUpdateState | null>(null);

  // Synchronisiert die Tailwind-`dark`-CSS-Klasse am Wurzelelement `<html>` bei Theme-Wechsel
  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
  }, [darkMode]);

  // Initialisiert beim App-Start Verlauf, Electron-App-Version und den Live-Listener für Auto-Updates
  useEffect(() => {
    loadImportHistory().then(setHistory).catch(() => {});
    window.kontaktDesktop?.getAppVersion?.().then((v) => {
      // Nur eine gültige, nicht-leere Versionszeichenkette übernimmt den statischen Fallback-Wert
      if (v) setAppVersion(v);
    }).catch(() => {});
    // Falls die App in Electron läuft, Update-Status-Events abonnieren und Cleanup-Funktion für Unmount zurückgeben
    if (window.kontaktDesktop?.onUpdateStatus) {
      return window.kontaktDesktop.onUpdateStatus((payload) => {
        setUpdateState(payload);
      });
    }
    return undefined;
  }, []);

  /**
   * Fügt neu eingelesene Kontakte hinzu, berechnet interne sowie Outlook-Duplikate neu
   * und ergänzt verarbeitete Quellen sowie optionale Hinweismeldungen.
   */
  const appendContacts = (
    incoming: Contact[],
    newSources: Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>,
    newNotices: string[],
  ) => {
    // Vorhandene und neue Kontakte direkt gegen den geladenen Outlook-Bestand auf Duplikate prüfen
    setContacts((prev) => detectDuplicates([...prev, ...incoming], outlookContacts));
    setSources((prev) => [...prev, ...newSources]);
    // Hinweise-Array nur aktualisieren, wenn tatsächlich neue Meldungen angefallen sind
    if (newNotices.length > 0) {
      setNotices((prev) => [...prev, ...newNotices]);
    }
  };

  /** Hängt neu ausgewählte oder abgelegte Dateien an die bestehende Scan-Warteschlange an. */
  const handleQueueFiles = (files: File[]) => {
    setQueuedFiles((prev) => [...prev, ...files]);
  };

  /** Entfernt eine einzelne Datei anhand ihres Listenindex aus der Scan-Warteschlange. */
  const handleRemoveQueuedFile = (index: number) => {
    // Alle Dateien behalten, deren Position nicht dem entfernten Index entspricht
    setQueuedFiles((prev) => prev.filter((_, idx) => idx !== index));
  };

  /** Leert die gesamte Scan-Warteschlange inklusive hinterlegter Access-Datenbankpasswörter. */
  const handleClearQueue = () => {
    setQueuedFiles([]);
    setPasswordsByFile({});
  };

  /** Speichert ein optionales Access-Datenbankpasswort für eine bestimmte Warteschlangen-Datei. */
  const handleChangeFilePassword = (fileKey: string, password: string) => {
    setPasswordsByFile((prev) => ({ ...prev, [fileKey]: password }));
  };

  /** Startet den Batch-Scan aller vorgemerkten Dateien mit Generationsschutz gegen veraltete Läufe. */
  const handleStartScan = async () => {
    // Leere Warteschlange oder parallelen Scanlauf direkt verhindern
    if (queuedFiles.length === 0 || isProcessing) return;
    const filesToScan = [...queuedFiles];
    const generation = ++scanGenerationRef.current;
    const controller = new AbortController();
    scanAbortRef.current = controller;

    setIsProcessing(true);
    setScanProgress({ current: 1, total: filesToScan.length, currentFile: filesToScan[0].name });
    // Scan-Pipeline absichern, damit Statusflags im `finally`-Block garantiert bereinigt werden
    try {
      const batch = await processUploadedFiles(filesToScan, defaultCountryCode, {
        signal: controller.signal,
        passwordsByFile,
        onProgress: (prog) => {
          // Fortschritt nur aktualisieren, wenn dieser Scan noch aktuell ist
          if (scanGenerationRef.current === generation) {
            setScanProgress(prog);
          }
        },
      });
      // Nach einem Neustart (handleStartNew) dürfen veraltete Ergebnisse keinen State mehr überschreiben
      if (scanGenerationRef.current !== generation) return;

      appendContacts(batch.contacts, batch.sources, batch.notices);
      // Bereits abgearbeitete Dateien aus der Warteschlange entfernen (bei Abbruch bleiben unerledigte stehen)
      setQueuedFiles((prev) => prev.slice(batch.processedCount));
      // Bei erkannten Tabellen zuerst das Spalten-Mapping-Modal öffnen, sonst bei Treffern direkt zu Schritt 2
      if (batch.pendingTables.length > 0) {
        setPendingTables((prev) => [...prev, ...batch.pendingTables]);
      } else if (!batch.aborted && batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      // UI-Sperre nur freigeben, wenn zwischenzeitlich kein neuer Scan / Reset gestartet wurde
      if (scanGenerationRef.current === generation) {
        scanAbortRef.current = null;
        setScanProgress(null);
        setIsProcessing(false);
      }
    }
  };

  /** Bricht den aktuell laufenden Datei- oder Text-Scan sofort ab. */
  const handleStopScan = () => {
    scanAbortRef.current?.abort();
  };

  /** Öffnet den nativen Ordner-Dialog und übernimmt gefundene Kontaktdateien in die Warteschlange. */
  const handlePickFolder = async () => {
    // Ordnerauswahl existiert nur in der Electron-Desktop-App
    if (!window.kontaktDesktop?.pickFolderFiles) return;
    const picked = await window.kontaktDesktop.pickFolderFiles();
    // Abgebrochenen Dialog oder leeren Ordner ohne Aktion beenden
    if (picked.length === 0) return;
    // Rohe IPC-Bytes in Browser-File-Objekte für die einheitliche Scan-Pipeline überführen
    const files = picked.map(
      (item) =>
        new File([new Uint8Array(item.bytes)], item.name, {
          type: item.mimeType || 'application/octet-stream',
        }),
    );
    handleQueueFiles(files);
  };

  /** Importiert ein Tabellenblatt aus einem Multi-Sheet-Workbook, ohne den Dialog zu schließen. */
  const handleImportKeepOpen = (mappedContacts: Contact[], sourceLabel: string) => {
    appendContacts(mappedContacts, [{ name: sourceLabel, count: mappedContacts.length, mode: 'local' }], []);
  };

  /** Übernimmt die gemappte Tabelle und wechselt außerhalb des State-Updaters bei Abschluss zu Schritt 2. */
  const handleConfirmMapping = (mappedContacts: Contact[], sourceLabel: string) => {
    appendContacts(mappedContacts, [{ name: sourceLabel, count: mappedContacts.length, mode: 'local' }], []);
    const remaining = pendingTables.slice(1);
    setPendingTables(remaining);
    // Schrittwechsel sauber außerhalb des React-State-Updaters anstoßen, sobald keine Tabelle mehr offen ist
    if (remaining.length === 0 && (contacts.length > 0 || mappedContacts.length > 0)) {
      setStep(2);
    }
  };

  /** Überspringt die aktuelle Tabelle und wechselt bei vorhandenen Kontakten weiter zu Schritt 2. */
  const handleCancelMapping = () => {
    const remaining = pendingTables.slice(1);
    setPendingTables(remaining);
    // Wenn die letzte offene Tabelle verworfen wurde, aber Kontakte vorliegen, zur Prüfung weiterleiten
    if (remaining.length === 0 && contacts.length > 0) {
      setStep(2);
    }
  };

  /** Analysiert frei eingefügten Text (Zwischenablage) mit Generationsschutz gegen späte Antworten. */
  const handlePasteSubmit = async (text: string) => {
    const generation = ++scanGenerationRef.current;
    const controller = new AbortController();
    scanAbortRef.current = controller;
    setIsProcessing(true);
    // Text-Heuristik bzw. Backend-Nachanalyse absichern, damit `isProcessing` stets zurückgesetzt wird
    try {
      const batch = await processPastedText(
        text,
        language === 'de' ? 'Zwischenablage' : 'Clipboard',
        defaultCountryCode,
        controller.signal,
      );
      // Veraltete Antworten nach zwischenzeitlichem Reset verwerfen
      if (scanGenerationRef.current !== generation) return;
      appendContacts(batch.contacts, batch.sources, batch.notices);
      // Bei erfolgreichem, nicht abgebrochenem Treffer automatisch zur Review-Ansicht wechseln
      if (!batch.aborted && batch.contacts.length > 0) {
        setStep(2);
      }
    } finally {
      // Nur der aktuell aktive Vorgang darf den Ladezustand wieder aufheben
      if (scanGenerationRef.current === generation) {
        scanAbortRef.current = null;
        setIsProcessing(false);
      }
    }
  };

  /** Lädt vordefinierte Beispielkontakte zum schnellen Testen aller Review- und Sync-Funktionen. */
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

  /** Aktiviert eine neue Outlook-Sitzung und lädt Zielordner sowie Bestandskontakte für Duplikatprüfung. */
  const activateSession = async (newSession: MicrosoftSession): Promise<MicrosoftSession> => {
    setSession(newSession);
    setIsCheckingOutlook(true);
    // Ordnerliste und Bestandskontakte parallel laden und anschließend Duplikate sofort abgleichen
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

  /** Meldet den Benutzer über Microsoft OAuth PKCE an und lädt anschließend Ordner & Duplikate. */
  const handleLoginMicrosoft = async (
    clientId?: string,
    tenantId?: string,
    loginHint?: string,
  ) => {
    const liveSession = await loginWithMicrosoft(clientId, tenantId, loginHint);
    await activateSession(liveSession);
  };

  /** Meldet den Benutzer per direktem SMTP-Login (nur im Arbeitsspeicher) für den vCard-Versand an. */
  const handleLoginEmailPassword = async (creds: EmailPasswordCredentials) => {
    const emailSession = await loginWithEmailPassword(creds);
    setSession(emailSession);
    setFolders([{ id: 'default', displayName: 'E-Mail-Versand (.vcf)', isDefault: true }]);
    setOutlookContacts([]);
  };

  /** Verbindet direkt mit lokal installiertem Windows Outlook Classic über COM. */
  const handleLoginLocalOutlook = async () => {
    const localSession = await connectLocalWindowsOutlook();
    await activateSession(localSession);
  };

  /** Startet eine lokale Demo-Sitzung ohne echte Kontoanbindung. */
  const handleLoginDemo = async () => activateSession(createDemoSession());

  /** Fragt manuell nach verfügbaren App-Updates und überträgt das `canInstallDirect`-Flag an den Header. */
  const handleCheckUpdates = async () => {
    // Update-Prüfung existiert nur innerhalb von Electron
    if (!window.kontaktDesktop?.checkForUpdates) return;
    setUpdateState({ status: 'checking' });
    // IPC-Update-Abfrage absichern, damit Netzwerkprobleme sauber als Fehlerstatus im Header erscheinen
    try {
      const res = await window.kontaktDesktop.checkForUpdates();
      // Rückgabe des Main-Prozesses in den UI-Update-Zustand übernehmen
      if (res) {
        setUpdateState({
          status: res.status,
          version: res.version,
          currentVersion: res.currentVersion,
          message: res.message,
          canInstallDirect: res.canInstallDirect,
        });
      }
    } catch (err) {
      setUpdateState({
        status: 'error',
        message: err instanceof Error ? err.message : String(err),
      });
    }
  };

  /** Stößt die Installation eines heruntergeladenen bzw. direkt installierbaren Updates an. */
  const handleInstallUpdate = () => {
    window.kontaktDesktop?.installUpdateNow?.();
  };

  /**
   * Synchronisiert die bestehende Outlook-Kontaktliste erneut für die Duplikaterkennung.
   * Falls noch keine Sitzung aktiv ist, wird automatisch der Demo-Abgleich gestartet.
   */
  const handleCheckOutlookDuplicates = async () => {
    // Ohne aktive Sitzung direkt eine Demo-Sitzung aktivieren, die bereits Bestandsabgleich enthält
    if (!session) {
      await handleLoginDemo();
      return;
    }
    setIsCheckingOutlook(true);
    // Abfrage des Bestandsadressbuchs absichern, damit das Lade-Flag immer zurückgesetzt wird
    try {
      const existing = await fetchExistingOutlookContacts(session);
      setOutlookContacts(existing);
      setContacts((prev) => detectDuplicates(prev, existing));
    } finally {
      setIsCheckingOutlook(false);
    }
  };

  /** Legt einen neuen Zielordner im aktiven Outlook-Konto an und ergänzt die Ordnerauswahl. */
  const handleCreateFolder = async (name: string): Promise<OutlookFolder> => {
    const activeSession = session ?? (await handleLoginDemo());
    const created = await createOutlookFolder(activeSession, name);
    setFolders((prev) => [...prev, created]);
    return created;
  };

  /** Speichert Änderungen an einem einzelnen Kontakt und aktualisiert sofort den Duplikatstatus. */
  const handleUpdateContact = (updated: Contact) => {
    // Bearbeiteten Kontakt über seine ID ersetzen und Duplikat-Badges neu berechnen
    setContacts((prev) =>
      detectDuplicates(
        prev.map((c) => (c.id === updated.id ? updated : c)),
        outlookContacts,
      ),
    );
  };

  /** Entfernt einen Kontakt endgültig aus der Arbeitsliste und aktualisiert verbleibende Duplikat-Paare. */
  const handleDeleteContact = (id: string) => {
    // Kontakt herausfiltern und verbleibende Einträge neu auf Dubletten prüfen
    setContacts((prev) =>
      detectDuplicates(
        prev.filter((c) => c.id !== id),
        outlookContacts,
      ),
    );
  };

  /** Schaltet den Auswahl-Haken (`selected`) eines einzelnen Kontakts um. */
  const handleToggleSelect = (id: string) => {
    // Nur den Kontakt mit passender ID invertieren
    setContacts((prev) =>
      prev.map((c) => (c.id === id ? { ...c, selected: !c.selected } : c)),
    );
  };

  /** Setzt oder entfernt den Auswahl-Haken (`selected`) für alle geladenen Kontakte gleichzeitig. */
  const handleToggleSelectAll = (selected: boolean) => {
    // Auswahlstatus einheitlich auf sämtliche Kontakte anwenden
    setContacts((prev) => prev.map((c) => ({ ...c, selected })));
  };

  /** Ändert die geplante Konfliktauflösung (`create`, `update`, `skip`) für ein einzelnes Duplikat. */
  const handleChangeDuplicateAction = (id: string, duplicateAction: DuplicateAction) => {
    // Zielkontakt anhand seiner ID aktualisieren
    setContacts((prev) =>
      prev.map((c) => (c.id === id ? { ...c, duplicateAction } : c)),
    );
  };

  /** Massenaktion: Markiert alle innerhalb der Importdateien erkannten Dubletten als „Überspringen“. */
  const handleBulkSkipFileDuplicates = () => {
    // Alle Kontakte mit `source === 'file'` auf `skip` umstellen
    setContacts((prev) =>
      prev.map((c) =>
        c.duplicate?.source === 'file' ? { ...c, duplicateAction: 'skip' } : c,
      ),
    );
  };

  /** Massenaktion: Stellt alle in Outlook gefundenen Duplikate auf „Smart zusammenführen“ (`update`). */
  const handleBulkMergeOutlookDuplicates = () => {
    // Alle Kontakte mit `source === 'outlook'` für den Smart-Merge vorsehen
    setContacts((prev) =>
      prev.map((c) =>
        c.duplicate?.source === 'outlook' ? { ...c, duplicateAction: 'update' } : c,
      ),
    );
  };

  /** Massenaktion: Wählt automatisch alle unvollständigen bzw. minderwertigen („Junk“) Kontakte ab. */
  const handleBulkDeselectJunk = () => {
    // Jeden per `isJunkContact` erkannten Rumpfkontakt von der Synchronisation ausschließen
    setContacts((prev) =>
      prev.map((c) => (isJunkContact(c) ? { ...c, selected: false } : c)),
    );
  };

  /** Massenaktion: Fügt allen aktuell ausgewählten Kontakten eine Kategorie/Tag dedupliziert hinzu. */
  const handleBulkAddCategory = (category: string) => {
    // Kategorie nur bei markierten Kontakten per Set ohne Doppelungen ergänzen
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

  /** Aktualisiert die Standard-Landesvorwahl und formatiert bestehende Rufnummern direkt nach. */
  const handleChangeDefaultCountryCode = (code: string) => {
    setDefaultCountryCode(code);
    // Wenn eine Landesvorwahl gewählt wurde, alle bisherigen Kontakte nachformatieren und neu abgleichen
    if (code) {
      setContacts((prev) =>
        detectDuplicates(reapplyCountryCode(prev, code), outlookContacts),
      );
    }
  };

  /** Protokolliert einen abgeschlossenen Sync im Verlauf und speichert ihn dauerhaft ab. */
  const handleSyncCompleted = (entry: ImportHistoryEntry) => {
    setHistory((prev) => {
      const next = [entry, ...prev];
      saveImportHistory(next);
      return next;
    });
  };

  /** Markiert einen Verlaufseintrag nach erfolgreichem 1-Klick-Undo als rückgängig gemacht. */
  const handleMarkUndone = (entryId: string) => {
    setHistory((prev) => {
      // Betroffenen Verlaufseintrag anhand seiner ID auf `undone: true` setzen
      const next = prev.map((e) => (e.id === entryId ? { ...e, undone: true } : e));
      saveImportHistory(next);
      return next;
    });
  };

  /** Setzt den kompletten Assistenten zurück und invalidiert noch laufende asynchrone Scans. */
  const handleStartNew = () => {
    // Generationszähler erhöhen und laufenden AbortController auslösen, um späte State-Updates abzuwehren
    scanGenerationRef.current++;
    scanAbortRef.current?.abort();
    scanAbortRef.current = null;
    setContacts([]);
    setPendingTables([]);
    setQueuedFiles([]);
    setPasswordsByFile({});
    setScanProgress(null);
    setIsProcessing(false);
    setSources([]);
    setNotices([]);
    setStep(1);
  };

  return (
    <div className="min-h-screen bg-[#f5f7fa] text-slate-900 transition-colors dark:bg-[#14171c] dark:text-slate-100">
      {/* Globale Kopfzeile mit Schritt-Navigation, Einfach-/Profi-Umschalter, Konto-Status, Verlauf und Auto-Updater */}
      <Header
        step={step}
        onSelectStep={setStep}
        hasContacts={contacts.length > 0}
        language={language}
        onToggleLanguage={() => setLanguage((l) => (l === 'de' ? 'en' : 'de'))}
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode((d) => !d)}
        guidedMode={guidedMode}
        onToggleGuidedMode={() => setGuidedMode((g) => !g)}
        session={session}
        onOpenConnectModal={() => setShowConnectModal(true)}
        onDisconnect={() => {
          void clearPersistedSession();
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

      {/* Sichtbares In-App-Update-Fortschritts- oder Fehlerbanner, damit Updates niemals stumm ablaufen */}
      {updateState &&
        (updateState.status === 'downloading' ||
          updateState.status === 'installing' ||
          updateState.status === 'restarting' ||
          updateState.status === 'error') && (
          <div className="mx-auto max-w-5xl px-6 pt-4">
            {updateState.status === 'error' ? (
              <div className="flex items-start justify-between gap-3 rounded-2xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-900 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
                <div className="flex items-start gap-2.5">
                  <AlertCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-600 dark:text-red-400" />
                  <div>
                    <div className="font-semibold">
                      {language === 'de' ? 'Update-Hinweis' : 'Update notice'}
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed">
                      {updateState.message ||
                        (language === 'de'
                          ? 'Das Update konnte nicht installiert werden.'
                          : 'Could not install the update.')}
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => setUpdateState(null)}
                  className="rounded-lg p-1 text-red-500 hover:bg-red-100 dark:hover:bg-red-900/50"
                  aria-label="Schließen"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            ) : (
              <div className="rounded-2xl border border-emerald-200 bg-emerald-50/90 px-5 py-4 text-sm text-emerald-950 shadow-xs dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-100">
                <div className="flex items-center justify-between gap-3">
                  <div className="flex items-center gap-2.5 font-semibold">
                    <Loader2 className="h-4 w-4 animate-spin text-emerald-600 dark:text-emerald-400" />
                    <span>
                      {updateState.message ||
                        (language === 'de'
                          ? 'Update wird installiert — bitte einen Moment warten...'
                          : 'Installing update — please wait a moment...')}
                    </span>
                  </div>
                  {typeof updateState.progress === 'number' && (
                    <span className="font-mono text-xs font-bold text-emerald-700 dark:text-emerald-300">
                      {updateState.progress} %
                    </span>
                  )}
                </div>
                <div className="mt-2.5 h-2.5 w-full overflow-hidden rounded-full bg-emerald-200/80 dark:bg-emerald-900/60">
                  <div
                    className="h-full rounded-full bg-emerald-600 transition-all duration-300 dark:bg-emerald-400"
                    style={{
                      width: `${Math.max(8, Math.min(100, updateState.progress ?? 35))}%`,
                    }}
                  />
                </div>
              </div>
            )}
          </div>
        )}

      <main className="px-6 py-8">
        {/* Interaktiver Schritt-Begleiter im Geführten Einfach-Modus */}
        {guidedMode && (
          <GuidedCoachBanner
            step={step}
            language={language}
            queuedCount={queuedFiles.length}
            contactCount={contacts.length}
            isConnected={Boolean(session)}
            connectedLabel={session ? `${session.userName} (${session.userEmail})` : undefined}
          />
        )}

        {/* Schritt 1: Dateien, Ordner oder eingefügten Text in Warteschlange sammeln und scannen */}
        {step === 1 && (
          <UploadStep
            language={language}
            guidedMode={guidedMode}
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

        {/* Schritt 2: Erkannte Kontakte prüfen, filtern, bearbeiten und Dubletten auflösen */}
        {step === 2 && (
          <ReviewStep
            contacts={contacts}
            outlookContacts={outlookContacts}
            language={language}
            guidedMode={guidedMode}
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

        {/* Schritt 3: Zielordner wählen, Kontakte in Outlook speichern oder lokal exportieren */}
        {step === 3 && (
          <SaveStep
            contacts={contacts}
            outlookContacts={outlookContacts}
            language={language}
            guidedMode={guidedMode}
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

      {/* Eindeutiger Key verhindert State-Wiederverwendung beim Wechsel auf die nächste Tabelle */}
      {pendingTables[0] && (
        <ColumnMappingModal
          key={`${pendingTables[0].fileName}-${pendingTables.length}`}
          inspection={pendingTables[0]}
          language={language}
          defaultCountryCode={defaultCountryCode}
          onCancel={handleCancelMapping}
          onImportKeepOpen={handleImportKeepOpen}
          onConfirm={handleConfirmMapping}
        />
      )}

      {/* Verlaufs-, Vollbackup- und 1-Klick-Undo-Modal bei Bedarf einblenden */}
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

      {/* Anmelde-Dialog für E-Mail/SMTP, Microsoft OAuth, lokales Outlook oder Demo-Modus */}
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
