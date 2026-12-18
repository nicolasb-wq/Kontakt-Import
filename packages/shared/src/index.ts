/**
 * @file index.ts
 * @description Zentraler Barrel-Einstiegspunkt des gemeinsamen Pakets `@kontakt-import/shared`.
 * Bündelt alle Domänentypen, Encoding-Hilfen, Normalisierungsfunktionen, Tabellen-Inspektoren,
 * Offline-Parser, Dublettenprüfung, Smart-Merge-Logik und Export-Konverter an einer Stelle.
 * Wird sowohl vom Desktop-Frontend (`apps/desktop/src/**`, `apps/desktop/electron/localOutlook.ts`)
 * als auch vom Backend (`apps/backend/src/app.ts`, `apps/backend/src/aiExtractor.ts`) importiert,
 * sodass beide Seiten mit identischer Daten- und Validierungslogik arbeiten.
 */

// Gemeinsame TypeScript-Domänentypen (Contact, OutlookExistingContact, TabularInspection, SyncReport usw.)
export * from './types.js';
// Zeichensatz-Erkennung (BOM, UTF-8/16, Windows-1252) und Mojibake-/NBSP-Reparatur
export * from './encoding.js';
// Normierung von Namen, Telefonnummern, Geburtsdaten, E-Mails sowie Kontakt-Validierung
export * from './normalize.js';
// Analyse tabellarischer Dateien (CSV/Excel/Access), Header-Mapping und Multi-Personen-Splitting
export * from './tableInspector.js';
// Lokale Parser für CSV, Excel, vCard, MECARD, LDIF, JSON, XML, HTML, RTF, EML und Freitext
export * from './parsers.js';
// Dublettenerkennung innerhalb von Dateien und gegen Outlook sowie Firmengruppierung
export * from './dedupe.js';
// Konvertierung bestehender Outlook-Kontakte und Feld-für-Feld-Smart-Merge mit Diff & Undo-Snapshot
export * from './merge.js';
// Export-Konverter (vCard 2.1/3.0/4.0, Einzel-vCard-ZIP, Outlook/Google-CSV, Excel, LDIF, HTML/PDF, Graph-Payload)
export * from './exporters.js';
