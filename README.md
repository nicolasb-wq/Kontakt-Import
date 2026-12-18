# Kontakt-Import

**Kontakt-Import** liest Kontakte aus beliebigen Dateien (Excel, CSV, vCard, Thunderbird LDIF, PDF, Word, E-Mail-Signaturen, QR-Codes, Visitenkarten) ein, bereinigt und sortiert sie und speichert sie in **einem Klick direkt in Microsoft Outlook** — ganz ohne Outlook-Import-Assistenten.

---

## Installation (1 Befehl für Windows, macOS & Linux)

Voraussetzung: [Node.js 20+](https://nodejs.org/)

Öffne **PowerShell / Terminal** (egal in welchem Ordner) und führe diesen **einen Befehl** aus:

```bash
npx -y --prefer-online github:nicolasb-wq/Kontakt-Import
```

### Was passiert automatisch?
1. Lädt die Software herunter (mit `--prefer-online` immer garantiert in der neuesten Version) und installiert sie sauber in deinen Benutzerordner (`%LOCALAPPDATA%\Kontakt-Import` unter Windows bzw. `~/.kontakt-import` unter macOS/Linux).
2. Stellt genau eine Frage: **„Soll ein Desktop-Button erstellt werden? (Ja / Nein)“**
3. Baut die App automatisch fertig, erstellt auf Wunsch den Desktop-Button (startet komplett **ohne Terminal**) und **öffnet Kontakt-Import direkt im Anschluss**.

---

## Funktionsumfang

- **Präzise Spaltenzuordnung & Mehrfach-Personen:** Erkennt automatisch deutsche Abkürzungen (`Vname 1`, `Nname 1`, `geb 1`, `Beruf 1`, `Mob 1`, `Str` + `Hnr`, `PLZ`, `Ort`, `Fa`, `KdNr`, `Bem` u. v. m.) und teilt nummerierte Zeilen wie `Vname 1` / `Vname 2` automatisch in getrennte Outlook-Kontakte mit gemeinsamen Adress-/Firmendaten auf.
- **In-App-Update:** Prüft beim Start automatisch (und jederzeit per **„Updates prüfen“**-Button) auf neue Versionen auf GitHub und installiert Updates auf Wunsch direkt per 1-Klick mit automatischem Neustart.
- **Start- & Stop-Steuerung:** Expliziter **Start**- & **Stop**-Knopf sowohl für das Scannen ausgewählter Dateien/Ordner als auch für die Übertragung zu Outlook — laufende Vorgänge lassen sich jederzeit sauber anhalten und wieder fortsetzen.
- **100 % offline & lokal verarbeitete Formate (jedes gängige Dokument):**
  - **Microsoft Access (`.accdb`, `.mdb`)** — wählt einzelne Access-Tabellen direkt offline aus (inkl. optionalem Passwort-Feld, fehlertoleranter Spalten-Erkennung & Windows-Access-Treiber-Fallback) und bietet einen **integrierten Tabellen-Editor** (*Daten ansehen & bearbeiten*) plus Multi-Tabellen-Import
  - **Tabellen:** Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`), LibreOffice Calc (`.ods`), CSV / TSV (inkl. automatischer Windows-1252-/Umlaut-Reparatur & CSV ohne Kopfzeile)
  - **Kontakt- & Datenformate:** vCard (`.vcf`/`.vcard`), Thunderbird LDIF (`.ldif`), JSON, XML
  - **Dokumente & E-Mails:** PDF, Word (`.docx`), LibreOffice Writer (`.odt`), Rich Text (`.rtf`), PowerPoint (`.pptx`), Outlook-E-Mails (`.msg`, `.eml`), HTML, TXT & Copy & Paste
  - **Bilder & QR-Codes:** QR-Codes (`BEGIN:VCARD` / `MECARD:`) 100 % offline + optional KI-Vision für Visitenkarten-Fotos
  - **Ganze Ordner** auf einmal importieren + Muster-Excel / Muster-CSV herunterladen
- **Sortieren, Smart-Merge & Sicherheit:**
  - Interaktives Spalten-Mapping mit speicherbaren Vorlagen & Presets (Outlook, Google Contacts alt/neu, HubSpot, Salesforce) und Inline-Tabelleneditor
  - Duplikat-Erkennung in Dateien **und** gegen bestehende Outlook-Kontakte
  - **Feld-für-Feld Smart-Merge** inkl. Vorher/Nachher-Vorschau (bestehende Outlook-Daten bleiben erhalten)
  - **Automatisches Backup & 1-Klick-Undo (Rückgängig)** + **Komplett-Backup des Outlook-Adressbuchs**
  - Tabellen-, Firmengruppen- und Outlook-Kontaktkarten-Ansicht, Bulk-Aktionen, Junk-Filter, Standard-Landesvorwahl (`+49`, `+43`, `+41`, `+1`)
- **Einfache Anmeldung (`Mit Outlook anmelden`):**
  - **1. Normale Anmeldung mit E-Mail & Passwort:** Direkt über GMX, Web.de, T-Online, IONOS, Strato, Gmail, Outlook u. v. m. (Zugangsdaten bleiben nur temporär im Arbeitsspeicher) für 1-Klick-Versand der Sammel-vCard direkt ans eigene Postfach.
  - **2. Direkt per Button:** **„Mit Microsoft / Outlook anmelden“** (OAuth 2.0 PKCE) für direkte Outlook-Ordner-Synchronisierung oder **„Lokales Windows Outlook verbinden“** (Windows COM, ganz ohne App-ID).
  - **Fallback & Exporte:** Lokaler Export als **vCard 2.1 / 3.0 / 4.0**, **Einzel-vCards (`.zip`)**, **Excel (`.xlsx`)**, **Outlook-CSV**, **Google-CSV**, **Thunderbird (`.ldif`)** und **druckbare PDF-Liste**
- **Oberfläche:** Moderner Microsoft-Fluent-Stil, **Deutsch & Englisch**, **Hell- & Dunkelmodus**

---

## Optionale Konfiguration (`.env`)

Während der Installation wird automatisch eine `.env` angelegt. Alle Basisfunktionen, die E-Mail-&-Passwort-Anmeldung, die lokale Windows-Outlook-Anbindung und der Demo-Modus laufen sofort ohne Anpassung (Client-ID lässt sich zudem direkt im App-Dialog eintragen). Optional in `.env`:
- `VITE_MICROSOFT_CLIENT_ID` — Microsoft Entra ID (Azure) App-ID für Live-Outlook-Sync (Redirect URI: `http://localhost:45892/callback`, Berechtigungen: `User.Read`, `Contacts.ReadWrite`, `offline_access`)
- `AI_API_KEY` — für KI-Vision auf fotografierten Visitenkarten ohne QR-Code
- `RESEND_API_KEY` oder `SMTP_*` — für den optionalen serverseitigen E-Mail-Versand der Sammel-vCard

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