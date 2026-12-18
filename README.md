# Kontakt-Import

**Kontakt-Import** liest Kontakte aus beliebigen Dateien (Excel, CSV, vCard, Thunderbird LDIF, PDF, Word, E-Mail-Signaturen, QR-Codes, Visitenkarten) ein, bereinigt und sortiert sie und speichert sie in **einem Klick direkt in Microsoft Outlook** — ganz ohne Outlook-Import-Assistenten.

---

## Installation (1 Befehl für Windows, macOS & Linux)

Voraussetzung: [Node.js 20+](https://nodejs.org/)

Öffne **PowerShell / Terminal** (egal in welchem Ordner) und führe diesen **einen Befehl** aus:

```bash
npx -y github:nicolasb-wq/Kontakt-Import
```

### Was passiert automatisch?
1. Lädt die Software herunter und installiert sie sauber in deinen Benutzerordner (`%LOCALAPPDATA%\Kontakt-Import` unter Windows bzw. `~/.kontakt-import` unter macOS/Linux).
2. Stellt genau eine Frage: **„Soll ein Desktop-Button erstellt werden? (Ja / Nein)“**
3. Baut die App automatisch fertig, erstellt auf Wunsch den Desktop-Button (startet komplett **ohne Terminal**) und **öffnet Kontakt-Import direkt im Anschluss**.

---

## Funktionsumfang

- **100 % offline & lokal verarbeitete Formate:**
  - Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`) mit Tabellenblatt-Auswahl (Sheet Picker)
  - CSV / TSV (inkl. automatischer Windows-1252- / Umlaut-Reparatur & CSV ohne Kopfzeile)
  - vCard (`.vcf`), Thunderbird LDIF (`.ldif`), JSON
  - PDF, Word (`.docx`), TXT, Copy & Paste (z. B. E-Mail-Signaturen)
  - QR-Codes (`BEGIN:VCARD` / `MECARD:`) direkt aus Bildern
  - Ganze Ordner auf einmal importieren + Muster-Excel / Muster-CSV herunterladen
- **Sortieren, Smart-Merge & Sicherheit:**
  - Interaktives Spalten-Mapping mit speicherbaren Vorlagen & Presets (Outlook, Google Contacts alt/neu, HubSpot, Salesforce)
  - Duplikat-Erkennung in Dateien **und** gegen bestehende Outlook-Kontakte
  - **Feld-für-Feld Smart-Merge** inkl. Vorher/Nachher-Vorschau (bestehende Outlook-Daten bleiben erhalten)
  - **Automatisches Backup & 1-Klick-Undo (Rückgängig)** + **Komplett-Backup des Outlook-Adressbuchs**
  - Tabellen-, Firmengruppen- und Outlook-Kontaktkarten-Ansicht, Bulk-Aktionen, Junk-Filter, Standard-Landesvorwahl (`+49`, `+43`, `+41`, `+1`)
- **Speichern & Exportieren:**
  - **Direkt in Outlook:** 1-Klick-Sync über Microsoft Graph API in wählbare (oder direkt neu angelegte) Outlook-Ordner inkl. Kategorien (plus Demo-Modus zum sofortigen Testen)
  - **Postfach-Signatur-Scan:** Liest optional Signaturen aus aktuellen Outlook-E-Mails aus
  - **Fallback & Exporte:** E-Mail-Versand (Resend/SMTP) + lokaler Export als **vCard 2.1 / 3.0 / 4.0**, **Einzel-vCards (`.zip`)**, **Excel (`.xlsx`)**, **Outlook-CSV**, **Google-CSV**, **Thunderbird (`.ldif`)** und **druckbare PDF-Liste**
- **Oberfläche:** Moderner Microsoft-Fluent-Stil, **Deutsch & Englisch**, **Hell- & Dunkelmodus**

---

## Optionale Konfiguration (`.env`)

Während der Installation wird automatisch eine `.env` angelegt. Alle Basisfunktionen und der Demo-Modus laufen sofort ohne Anpassung. Optional lassen sich dort ergänzen:
- `VITE_MICROSOFT_CLIENT_ID` — eigene Microsoft Entra ID (Azure) App-ID für Live-Outlook-Sync (Redirect URI: `http://localhost:45892/callback`, Berechtigungen: `User.Read`, `Contacts.ReadWrite`, `Mail.Read`, `offline_access`)
- `AI_API_KEY` — für KI-Vision auf fotografierten Visitenkarten ohne QR-Code
- `RESEND_API_KEY` oder `SMTP_*` — für den optionalen E-Mail-Versand der Sammel-vCard

---

## Entwicklung & eigene Installer-Dateien bauen

```bash
# Im geklonten Repository:
npm install
npm run build
npm run typecheck
npm test

# Eigenständige Installer bauen (Ausgabe in release/)
npm run build:installer:win   # Windows Setup (.exe)
npm run build:installer:mac   # macOS (.pkg & .dmg)
```