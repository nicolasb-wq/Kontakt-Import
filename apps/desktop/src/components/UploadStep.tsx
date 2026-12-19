/**
 * @file UploadStep.tsx
 * @description Schritt 1 des 3-Schritt-Assistenten: Aufnahme von Einzeldateien (Drag & Drop oder
 * Dateiauswahl), ganzen Ordnern (rekursiv via Electron-IPC oder Browser-Verzeichnisauswahl)
 * und frei eingefügtem Zwischenablage-Text. Verwaltet zudem optionale Passwörter für geschützte
 * Access-Datenbanken (`.accdb`/`.mdb`), zeigt den Live-Scanfortschritt samt Start-/Stopp-Steuerung
 * und stellt herunterladbare Musterdateien sowie Demokontakte bereit.
 * Wichtigkeit: Bildet das zentrale Eingangsportal der Daten-Pipeline und verhindert unkontrollierte
 * Dateiuploads während eines laufenden Scan-Vorgangs.
 * Zusammenhänge: Wird von `App.tsx` gerendert, nutzt Typen aus `services/fileProcessor.ts`
 * (`ScanProgress`), Hilfsfunktionen aus `@kontakt-import/shared` sowie Übersetzungen aus `i18n.ts`.
 */

import { useRef, useState } from 'react';
import {
  ArrowRight,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  Database,
  Download,
  FileSpreadsheet,
  FolderOpen,
  KeyRound,
  Loader2,
  Play,
  Sparkles,
  Square,
  Trash2,
  UploadCloud,
  Wand2,
  X,
} from 'lucide-react';
import {
  createSampleCsvText,
  createSampleExcelBuffer,
  getFileExtension,
} from '@kontakt-import/shared';
import { translations, type Language } from '../i18n';
import type { ScanProgress } from '../services/fileProcessor';

/**
 * Zusammenfassung einer bereits verarbeiteten Importquelle für die Statusleiste in Schritt 1.
 * Wird von `App.tsx` nach Abschluss eines Datei- oder Zwischenablage-Scans übergeben.
 */
interface SourceSummary {
  /** Anzeigename der Quelle (Dateiname, Tabellenblatt oder „Zwischenablage“). */
  name: string;
  /** Anzahl der aus dieser Quelle erfolgreich extrahierten Kontakte. */
  count: number;
  /** Verwendete Erkennungsmethode (`local` = strukturierter Parser, `ai` = KI/OCR, `heuristic` = Textmuster). */
  mode: 'local' | 'ai' | 'heuristic';
}

/**
 * Eingabe-Props für `UploadStep`.
 * Verbindet Dateiwarteschlange, Passwortverwaltung, Scan-Steuerung und Beispiel-Aktionen mit `App.tsx`.
 */
interface UploadStepProps {
  /** Aktive Benutzeroberflächen-Sprache (`de` oder `en`). */
  language: Language;
  /** Aktiviert die reduzierte, besonders einfach lesbare Oberfläche (Hick’s Law & Progressive Disclosure). */
  guidedMode?: boolean;
  /** Kennzeichnet, ob aktuell ein Datei- oder Text-Scan läuft (sperrt Dropzone und Queue-Edits). */
  isProcessing: boolean;
  /** Gesamtzahl der bisher geladenen Kontakte über alle verarbeiteten Quellen hinweg. */
  contactCount: number;
  /** Liste aller bereits eingelesenen Quellen inklusive Kontaktanzahl. */
  sources: SourceSummary[];
  /** Warnungen oder Hinweise aus abgeschlossenen Scan-Durchläufen (z. B. fehlgeschlagene Dateien). */
  notices: string[];
  /** Vorgemerkte, noch nicht gescannte Dateien in der Warteschlange. */
  queuedFiles: File[];
  /** Optionale Access-Datenbankpasswörter, indiziert über Dateischlüssel (`name::size`). */
  passwordsByFile: Record<string, string>;
  /** Aktueller Fortschritt des laufenden Batch-Scans oder `null`. */
  scanProgress: ScanProgress | null;
  /** Fügt neu gewählte oder abgelegte Dateien der Warteschlange hinzu. */
  onQueueFiles: (files: File[]) => void;
  /** Entfernt eine einzelne Datei anhand ihres Index aus der Warteschlange. */
  onRemoveQueuedFile: (index: number) => void;
  /** Leert die komplette Dateiwarteschlange inklusive hinterlegter Passwörter. */
  onClearQueue: () => void;
  /** Aktualisiert das Access-Passwort zu einer Datei in der Warteschlange. */
  onChangeFilePassword: (fileName: string, password: string) => void;
  /** Startet die Verarbeitung aller Dateien in `queuedFiles`. */
  onStartScan: () => Promise<void>;
  /** Bricht den aktuell laufenden Scan über einen `AbortController` ab. */
  onStopScan: () => void;
  /** Öffnet im Desktop-Modus den nativen Ordner-Dialog zum rekursiven Einlesen. */
  onPickFolder: () => Promise<void>;
  /** Übergibt frei eingefügten Text (z. B. E-Mail-Signatur) zur sofortigen Analyse. */
  onPasteSubmit: (text: string) => Promise<void>;
  /** Lädt vordefinierte Beispielkontakte und springt direkt zu Schritt 2. */
  onLoadSamples: () => void;
  /** Navigiert weiter zu Schritt 2 (Sortieren & Prüfen), sobald Kontakte vorhanden sind. */
  onContinue: () => void;
}

/**
 * Schritt-1-Ansicht zum Sammeln, Vorbereiten und Starten von Kontakt-Quellen.
 * @param props Zustandsdaten und Steuerungs-Callbacks aus `App.tsx`.
 * @returns Gerenderte Upload-, Warteschlangen- und Zwischenablage-Oberfläche.
 */
export function UploadStep({
  language,
  guidedMode = true,
  isProcessing,
  contactCount,
  sources,
  notices,
  queuedFiles,
  passwordsByFile,
  scanProgress,
  onQueueFiles,
  onRemoveQueuedFile,
  onClearQueue,
  onChangeFilePassword,
  onStartScan,
  onStopScan,
  onPickFolder,
  onPasteSubmit,
  onLoadSamples,
  onContinue,
}: UploadStepProps) {
  // Lokalisierte Texte für den Upload-Bereich laden
  const t = translations[language].upload;
  // Verstecktes Datei-Input-Element für Mehrfachauswahl per Klick
  const inputRef = useRef<HTMLInputElement>(null);
  // Verstecktes Ordner-Input-Element als Browser-Fallback ohne Electron-IPC
  const folderInputRef = useRef<HTMLInputElement>(null);
  // Markiert aktives Hover-Ziehen über der Dropzone
  const [dragging, setDragging] = useState(false);
  // Eingabetext im Zwischenablage-/Signatur-Feld
  const [pastedText, setPastedText] = useState('');
  // Einklapp-Zustand für Nebenoptionen (Text einfügen / Beispieldateien) im Geführten Modus
  const [showExtraOptions, setShowExtraOptions] = useState(false);

  /**
   * Verarbeitet per Drag & Drop abgelegte Dateien und legt sie in die Scan-Warteschlange.
   * @param e React-Drag-Ereignis mit den abgelegten Dateien.
   */
  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const files = Array.from(e.dataTransfer.files);
    // Nur bei tatsächlich abgelegten Dateien die Warteschlange aktualisieren
    if (files.length > 0) {
      onQueueFiles(files);
    }
  };

  /**
   * Übernimmt Dateien aus den versteckten `<input type="file">`-Dialogen in die Warteschlange.
   * Setzt anschließend das Eingabefeld zurück, damit dieselbe Datei erneut gewählt werden kann.
   * @param e Änderungsereignis des Datei-Eingabefelds.
   */
  const handleFileInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    // Leere Auswahlen (z. B. Dialog abgebrochen) ignorieren
    if (files.length > 0) {
      onQueueFiles(files);
      e.target.value = '';
    }
  };

  /**
   * Öffnet die Ordnerauswahl: bevorzugt den nativen Electron-IPC-Dialog und weicht im Browser
   * auf das versteckte `webkitdirectory`-Input aus.
   */
  const handleFolderClick = async () => {
    // Im Electron-Desktop-Kontext den rekursiven nativen Ordnerpicker verwenden
    if (window.kontaktDesktop?.pickFolderFiles) {
      await onPickFolder();
    } else {
      // Im reinen Webbrowser das versteckte Verzeichnis-Input auslösen
      folderInputRef.current?.click();
    }
  };

  /**
   * Erzeugt und speichert eine Beispiel-Kontaktdatei (Excel oder CSV) als Testvorlage.
   * Nutzt in Electron den nativen Speicherdialog und im Browser einen temporären Blob-Download.
   * @param kind Gewünschtes Vorlagenformat (`xlsx` oder `csv`).
   */
  const downloadSample = async (kind: 'xlsx' | 'csv') => {
    // CSV-Variante über Text-Export erzeugen und speichern
    if (kind === 'csv') {
      const text = createSampleCsvText();
      // Electron-Speicherdialog bevorzugen, falls verfügbar
      if (window.kontaktDesktop?.saveTextFile) {
        await window.kontaktDesktop.saveTextFile({
          defaultName: 'muster-kontakte.csv',
          content: text,
          filterName: 'CSV Datei',
          extension: 'csv',
        });
        return;
      }
      const blob = new Blob([text], { type: 'text/csv;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'muster-kontakte.csv';
      a.click();
      // Kurz verzögert freigeben, damit der Browser den Download zuverlässig abschließt
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      return;
    }

    // Excel-Musterarbeitsmappe als binären Puffer generieren
    const bytes = createSampleExcelBuffer();
    // Im Desktop-Modus nativen Binär-Speicherdialog verwenden
    if (window.kontaktDesktop?.saveBinaryFile) {
      await window.kontaktDesktop.saveBinaryFile({
        defaultName: 'muster-kontakte.xlsx',
        bytes: Array.from(bytes),
        filterName: 'Excel Datei',
        extension: 'xlsx',
      });
      return;
    }
    const blob = new Blob([bytes.slice()], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'muster-kontakte.xlsx';
    a.click();
    // Temporäre Object-URL nach Downloadstart wieder aufräumen
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  /**
   * Sendet den eingegebenen Rohtext aus der Zwischenablage-Box an die Erkennungs-Pipeline
   * und leert anschließend das Textfeld.
   */
  const handlePaste = async () => {
    // Leere oder nur aus Leerzeichen bestehende Eingaben nicht analysieren
    if (!pastedText.trim()) return;
    await onPasteSubmit(pastedText);
    setPastedText('');
  };

  return (
    <div className="mx-auto max-w-4xl space-y-6">
      {/* Im Profi-Modus volle Titel- und Beispielleiste anzeigen; im Geführten Modus übernimmt das Coach-Banner die Führung */}
      {!guidedMode && (
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div>
            <h2 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-slate-100">
              {t.title}
            </h2>
            <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{t.description}</p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => downloadSample('xlsx')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              <Download className="h-3.5 w-3.5" />
              {t.sampleExcel}
            </button>
            <button
              type="button"
              onClick={() => downloadSample('csv')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              <Download className="h-3.5 w-3.5" />
              {t.sampleCsv}
            </button>
            <button
              type="button"
              onClick={onLoadSamples}
              disabled={isProcessing}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 shadow-2xs hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              <Wand2 className="h-3.5 w-3.5 text-[#0078d4] dark:text-[#4cc2ff]" />
              {t.loadDemoButton}
            </button>
          </div>
        </div>
      )}

      {/* Drag & Drop Card (während laufendem Scan gesperrt) */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          // Drag-Markierung nur aktivieren, wenn gerade kein Scan läuft
          if (!isProcessing) setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => {
          // Während eines laufenden Scans keine neuen Dateien per Drop annehmen
          if (isProcessing) {
            e.preventDefault();
            setDragging(false);
            return;
          }
          handleDrop(e);
        }}
        onClick={() => {
          // Dateiauswahl per Klick nur im Ruhezustand öffnen
          if (!isProcessing) inputRef.current?.click();
        }}
        className={`group rounded-2xl border-2 border-dashed p-10 text-center transition-all ${
          isProcessing
            ? 'cursor-not-allowed border-slate-200 bg-slate-50/70 opacity-75 dark:border-slate-800 dark:bg-[#1e222a]/60'
            : dragging
              ? 'cursor-pointer border-[#0078d4] bg-[#0078d4]/5 dark:border-[#4cc2ff] dark:bg-[#4cc2ff]/10'
              : 'cursor-pointer border-slate-300 bg-white hover:border-[#0078d4]/70 hover:bg-slate-50/70 dark:border-slate-700 dark:bg-[#1e222a] dark:hover:border-[#4cc2ff]/70'
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          multiple
          disabled={isProcessing}
          onChange={handleFileInput}
          className="hidden"
        />
        <input
          ref={folderInputRef}
          type="file"
          multiple
          disabled={isProcessing}
          webkitdirectory=""
          onChange={handleFileInput}
          className="hidden"
        />

        <div className="mx-auto flex h-16 w-16 items-center justify-center rounded-2xl bg-[#0078d4]/10 text-[#0078d4] transition-transform group-hover:scale-105 dark:bg-[#4cc2ff]/15 dark:text-[#4cc2ff]">
          {/* Zeigt während des Scannens einen Spinner statt des Upload-Symbols */}
          {isProcessing ? (
            <Loader2 className="h-8 w-8 animate-spin" />
          ) : (
            <UploadCloud className="h-8 w-8" />
          )}
        </div>

        <p className={`mt-4 font-semibold text-slate-900 dark:text-slate-100 ${guidedMode ? 'text-xl' : 'text-base'}`}>
          {isProcessing
            ? t.processing
            : guidedMode
              ? language === 'de'
                ? 'Kontakt-Datei hier ablegen oder auswählen'
                : 'Drop your contact file here or choose from PC'
              : t.dropTitle}
        </p>
        <p className={`mt-1.5 text-slate-500 dark:text-slate-400 ${guidedMode ? 'text-sm' : 'text-xs'}`}>
          {t.dropHint}
        </p>

        {/* Im Geführten Modus: großer, unverwechselbarer Hauptknopf nach Fitts’s Law & Von-Restorff-Effekt */}
        <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
          {guidedMode && (
            <button
              type="button"
              disabled={isProcessing}
              onClick={(e) => {
                e.stopPropagation();
                if (!isProcessing) inputRef.current?.click();
              }}
              className="inline-flex min-h-[52px] items-center gap-2.5 rounded-xl bg-[#0078d4] px-7 py-3 text-base font-bold text-white shadow-md hover:bg-[#106ebe] disabled:opacity-50 dark:bg-[#4cc2ff] dark:text-slate-950 dark:hover:bg-[#3aa8e0]"
            >
              <UploadCloud className="h-5 w-5" />
              {language === 'de' ? 'Datei vom PC auswählen' : 'Choose file from PC'}
            </button>
          )}
          <button
            type="button"
            disabled={isProcessing}
            onClick={(e) => {
              e.stopPropagation();
              handleFolderClick();
            }}
            className={`inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 ${
              guidedMode ? 'min-h-[52px] px-5 py-3 text-sm' : 'px-3.5 py-1.5 text-xs'
            }`}
          >
            <FolderOpen className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
            {t.pickFolder}
          </button>
        </div>

        {/* Format-Badges im Profi-Modus direkt einblenden (im Einfach-Modus visuell ruhig halten) */}
        {!guidedMode && (
          <div className="mt-5 flex flex-wrap justify-center gap-2">
            <span className="inline-flex items-center gap-1.5 rounded-full bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
              <FileSpreadsheet className="h-3.5 w-3.5" />
              {t.localBadge}
            </span>
            <span className="inline-flex items-center gap-1.5 rounded-full bg-blue-50 px-3 py-1 text-xs font-medium text-[#0078d4] dark:bg-blue-950/60 dark:text-[#4cc2ff]">
              <Sparkles className="h-3.5 w-3.5" />
              {t.aiBadge}
            </span>
          </div>
        )}
      </div>

      {/* Warteschlangen-Steuerung & Live-Fortschritt: nur einblenden, wenn Dateien vorgemerkt sind oder ein Scan läuft */}
      {(queuedFiles.length > 0 || isProcessing) && (
        <div className="rounded-2xl border-2 border-emerald-200 bg-white p-5 shadow-xs dark:border-emerald-900/60 dark:bg-[#1e222a]">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <h3 className={`font-semibold text-slate-900 dark:text-slate-100 ${guidedMode ? 'text-base' : 'text-sm'}`}>
                {t.queueTitle} ({queuedFiles.length})
              </h3>
              <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">{t.queueHint}</p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                disabled={isProcessing}
                onClick={() => inputRef.current?.click()}
                className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                {t.addMoreToQueue}
              </button>
              {/* Leeren-Schaltfläche nur anzeigen, solange noch Dateien in der Warteschlange liegen */}
              {queuedFiles.length > 0 && (
                <button
                  type="button"
                  disabled={isProcessing}
                  onClick={onClearQueue}
                  className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 disabled:opacity-40 dark:border-slate-700 dark:text-slate-300"
                >
                  <Trash2 className="h-3 w-3" />
                  {t.queueClear}
                </button>
              )}
            </div>
          </div>

          {/* Dateiliste mit Typ-Badge, Größe und optionalem Access-Passwortfeld */}
          {queuedFiles.length > 0 && (
            <ul className="mt-3 max-h-56 space-y-2 overflow-y-auto pr-1">
              {/* Durchläuft alle vorgemerkten Dateien der Warteschlange */}
              {queuedFiles.map((file, idx) => {
                // Dateiendung für Typ-Badge und Access-Datenbankerkennung bestimmen
                const ext = getFileExtension(file.name);
                // Access-Datenbanken erhalten eine eigene Passwortabfrage vor dem Scan
                const isAccdb = ext === 'accdb' || ext === 'mdb';
                // Dateigröße zur kompakten Anzeige auf mindestens 1 KB aufrunden
                const sizeKb = Math.max(1, Math.round(file.size / 1024));
                // Eindeutiger Schlüssel aus Name und Größe für die Passwortzuordnung
                const fileKey = `${file.name}::${file.size}`;
                return (
                  <li
                    key={`${fileKey}::${idx}`}
                    className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-100 bg-slate-50/70 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-900/50"
                  >
                    <div className="flex min-w-0 flex-1 items-center gap-2">
                      {/* Access-Datenbanken mit Datenbank-Icon hervorheben, sonstige Dateien mit Endungs-Tag */}
                      {isAccdb ? (
                        <span className="inline-flex shrink-0 items-center gap-1 rounded bg-purple-100 px-1.5 py-0.5 text-[10px] font-bold text-purple-800 dark:bg-purple-950/70 dark:text-purple-200">
                          <Database className="h-3 w-3" />
                          {ext.toUpperCase()}
                        </span>
                      ) : (
                        <span className="shrink-0 rounded bg-slate-200 px-1.5 py-0.5 text-[10px] font-semibold text-slate-700 dark:bg-slate-800 dark:text-slate-300">
                          {(ext || 'DOC').toUpperCase()}
                        </span>
                      )}
                      <span className="truncate font-medium text-slate-800 dark:text-slate-100">
                        {file.name}
                      </span>
                      <span className="shrink-0 text-[11px] text-slate-400">({sizeKb} KB)</span>
                    </div>

                    <div className="flex items-center gap-2">
                      {/* Passworteingabe nur für potentiell verschlüsselte Access-Datenbanken einblenden */}
                      {isAccdb && (
                        <div className="relative flex items-center">
                          <KeyRound className="pointer-events-none absolute left-2 h-3 w-3 text-slate-400" />
                          <input
                            type="password"
                            disabled={isProcessing}
                            value={passwordsByFile[fileKey] ?? passwordsByFile[file.name] ?? ''}
                            onChange={(e) => onChangeFilePassword(fileKey, e.target.value)}
                            placeholder={t.accdbPasswordPlaceholder}
                            className="w-40 rounded-lg border border-slate-200 bg-white py-1 pr-2 pl-6 text-[11px] text-slate-900 focus:border-[#0078d4] focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                          />
                        </div>
                      )}
                      <button
                        type="button"
                        disabled={isProcessing}
                        onClick={() => onRemoveQueuedFile(idx)}
                        className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-40 dark:hover:bg-red-950/40"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  </li>
                );
              })}
            </ul>
          )}

          {/* Live-Scan-Fortschritt während der Verarbeitung einblenden */}
          {isProcessing && (
            <div className="mt-4 space-y-1.5 rounded-xl bg-slate-50 p-3 dark:bg-slate-900/60">
              <div className="flex items-center justify-between text-xs font-medium text-slate-700 dark:text-slate-200">
                <span className="flex items-center gap-2 truncate">
                  <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin text-[#0078d4]" />
                  {/* Detaillierte Dateianzeige nutzen sobald ScanProgress vorliegt, sonst allgemeinen Hinweistext */}
                  {scanProgress
                    ? t.scanProgress
                        .replace('{current}', String(scanProgress.current))
                        .replace('{total}', String(scanProgress.total))
                        .replace('{file}', scanProgress.currentFile)
                    : t.processing}
                </span>
                {/* Prozentwert nur rendern, wenn eine Gesamtzahl > 0 bekannt ist */}
                {scanProgress && scanProgress.total > 0 && (
                  <span className="shrink-0 pl-2">
                    {Math.round((scanProgress.current / scanProgress.total) * 100)}%
                  </span>
                )}
              </div>
              {/* Visueller Fortschrittsbalken für Batch-Läufe mit bekannter Dateianzahl */}
              {scanProgress && scanProgress.total > 0 && (
                <div className="h-2 overflow-hidden rounded-full bg-slate-200 dark:bg-slate-700">
                  <div
                    className="h-full bg-[#0078d4] transition-all dark:bg-[#4cc2ff]"
                    style={{
                      width: `${Math.round((scanProgress.current / scanProgress.total) * 100)}%`,
                    }}
                  />
                </div>
              )}
            </div>
          )}

          {/* Start- & Abbruch-Schaltflächen */}
          <div className="mt-4 flex flex-wrap items-center gap-3">
            <button
              type="button"
              disabled={isProcessing || queuedFiles.length === 0}
              onClick={onStartScan}
              className={`inline-flex items-center gap-2 rounded-xl bg-emerald-600 font-bold text-white shadow-md hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-40 ${
                guidedMode ? 'min-h-[52px] px-7 py-3 text-base' : 'px-5 py-2.5 text-sm'
              }`}
            >
              {/* Spinner während aktivem Scan, sonst Start-Symbol */}
              {isProcessing ? (
                <Loader2 className="h-5 w-5 animate-spin" />
              ) : (
                <Play className="h-5 w-5 fill-current" />
              )}
              {guidedMode
                ? language === 'de'
                  ? 'Kontakte jetzt einlesen'
                  : 'Read contacts now'
                : t.startScan}
            </button>

            <button
              type="button"
              disabled={!isProcessing}
              onClick={onStopScan}
              className={`inline-flex items-center gap-2 rounded-xl font-semibold transition-colors ${
                guidedMode ? 'min-h-[52px] px-5 py-3 text-sm' : 'px-5 py-2.5 text-sm'
              } ${
                isProcessing
                  ? 'bg-red-600 text-white shadow-sm hover:bg-red-700'
                  : 'cursor-not-allowed border border-slate-200 bg-slate-100 text-slate-400 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-500'
              }`}
            >
              <Square className="h-4 w-4 fill-current" />
              {t.stopScan}
            </button>
          </div>
        </div>
      )}

      {/* Progressive Disclosure im Geführten Modus: Text-Einfügen & Beispieldateien sauber einklappbar */}
      {guidedMode ? (
        <div className="rounded-2xl border border-slate-200 bg-white dark:border-slate-800 dark:bg-[#1e222a]">
          <button
            type="button"
            onClick={() => setShowExtraOptions((v) => !v)}
            className="flex w-full items-center justify-between px-5 py-3.5 text-left text-sm font-medium text-slate-700 hover:bg-slate-50 dark:text-slate-200 dark:hover:bg-slate-800/40"
          >
            <span>
              {language === 'de'
                ? 'Weitere Optionen (Text einfügen oder mit Beispieldaten testen)'
                : 'More options (paste text or try sample data)'}
            </span>
            {showExtraOptions ? (
              <ChevronUp className="h-4 w-4 text-slate-400" />
            ) : (
              <ChevronDown className="h-4 w-4 text-slate-400" />
            )}
          </button>

          {showExtraOptions && (
            <div className="space-y-4 border-t border-slate-100 p-5 dark:border-slate-800">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={onLoadSamples}
                  disabled={isProcessing}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                >
                  <Wand2 className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
                  {t.loadDemoButton}
                </button>
                <button
                  type="button"
                  onClick={() => downloadSample('xlsx')}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  <Download className="h-3.5 w-3.5" />
                  {t.sampleExcel}
                </button>
                <button
                  type="button"
                  onClick={() => downloadSample('csv')}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  <Download className="h-3.5 w-3.5" />
                  {t.sampleCsv}
                </button>
              </div>

              <div>
                <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-slate-100">
                  <ClipboardPaste className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
                  <span>{t.pasteTitle}</span>
                </div>
                <textarea
                  value={pastedText}
                  onChange={(e) => setPastedText(e.target.value)}
                  rows={4}
                  placeholder={t.pastePlaceholder}
                  className="mt-2.5 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900/60 dark:text-slate-100 dark:focus:border-[#4cc2ff]"
                />
                <div className="mt-2.5 flex justify-end">
                  <button
                    type="button"
                    disabled={isProcessing || !pastedText.trim()}
                    onClick={handlePaste}
                    className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2 text-sm font-medium text-white hover:bg-slate-800 disabled:opacity-40 dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
                  >
                    <Sparkles className="h-4 w-4" />
                    {t.pasteButton}
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      ) : (
        /* Profi-Ansicht: Zwischenablage- & Freitext-Karte direkt sichtbar */
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-2xs dark:border-slate-800 dark:bg-[#1e222a]">
          <div className="flex items-center gap-2 text-sm font-semibold text-slate-900 dark:text-slate-100">
            <ClipboardPaste className="h-4 w-4 text-[#0078d4] dark:text-[#4cc2ff]" />
            <span>{t.pasteTitle}</span>
          </div>
          <textarea
            value={pastedText}
            onChange={(e) => setPastedText(e.target.value)}
            rows={4}
            placeholder={t.pastePlaceholder}
            className="mt-3 w-full rounded-xl border border-slate-200 bg-slate-50 p-3 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0078d4] focus:bg-white focus:outline-none dark:border-slate-700 dark:bg-slate-900/60 dark:text-slate-100 dark:focus:border-[#4cc2ff]"
          />
          <div className="mt-3 flex justify-end">
            <button
              type="button"
              disabled={isProcessing || !pastedText.trim()}
              onClick={handlePaste}
              className="inline-flex items-center gap-2 rounded-lg bg-slate-900 px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 disabled:opacity-40 dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white"
            >
              <Sparkles className="h-3.5 w-3.5" />
              {t.pasteButton}
            </button>
          </div>
        </div>
      )}

      {/* Hinweismeldungen aus abgeschlossenen Scan-Durchläufen */}
      {notices.length > 0 && (
        <div className="space-y-1.5 rounded-xl border border-amber-200 bg-amber-50 p-4 text-xs text-amber-900 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-200">
          {/* Gibt jeden Hinweis aus dem Scanlauf als eigene Zeile aus */}
          {notices.map((n, i) => (
            <p key={i}>• {n}</p>
          ))}
        </div>
      )}

      {/* Zusammenfassung geladener Quellen und Weiter-Button zu Schritt 2 */}
      {contactCount > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-4 rounded-2xl border border-[#0078d4]/30 bg-[#0078d4]/5 p-5 dark:border-[#4cc2ff]/30 dark:bg-[#4cc2ff]/10">
          <div>
            <p className={`font-semibold text-slate-900 dark:text-slate-100 ${guidedMode ? 'text-base' : 'text-sm'}`}>
              {contactCount} {t.contactsFound}
            </p>
            <div className="mt-1.5 flex flex-wrap gap-1.5">
              {/* Listet jede erfolgreich importierte Datei bzw. Quelle mit Kontaktanzahl als Chip auf */}
              {sources.map((s, idx) => (
                <span
                  key={`${s.name}-${idx}`}
                  className="rounded-md bg-white px-2 py-0.5 text-xs text-slate-700 shadow-2xs dark:bg-slate-800 dark:text-slate-300"
                >
                  {s.name} ({s.count})
                </span>
              ))}
            </div>
          </div>

          <button
            type="button"
            onClick={onContinue}
            className={`inline-flex items-center gap-2 rounded-xl bg-[#0078d4] font-bold text-white shadow-sm hover:bg-[#106ebe] dark:bg-[#4cc2ff] dark:text-slate-950 dark:hover:bg-[#3aa8e0] ${
              guidedMode ? 'min-h-[48px] px-6 py-3 text-base' : 'px-5 py-2.5 text-sm'
            }`}
          >
            {t.continueButton}
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      )}
    </div>
  );
}
