# Kontakt-Import

**Kontakt-Import** liest Kontakte aus beliebigen Dateien (Excel, CSV, Access-Datenbanken (`.accdb`/`.mdb`), vCard, Thunderbird LDIF, PDF, Word, Outlook-E-Mails, QR-Codes, Visitenkarten) ein, bereinigt und sortiert sie und speichert sie in **einem Klick direkt in Microsoft Outlook** — ganz ohne Outlook-Import-Assistenten.

---

## Installation ohne Voraussetzungen (1 Befehl für Windows, macOS & Linux)

**Keine Vorkenntnisse und keine vorab installierte Software nötig** — Node.js 22 LTS, alle Abhängigkeiten, die Desktop-Runtime sowie künftige Updates werden **vollautomatisch** eingerichtet und aktualisiert (kein Git, keine Admin-Rechte und keine PowerShell-Skriptfreigabe nötig).

### Windows (PowerShell)

```powershell
irm https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.ps1 | iex
```

*(In der Eingabeaufforderung `cmd` oder über `Win + R`: `powershell -c "irm https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.ps1 | iex"`)*

### macOS & Linux (Terminal)

```bash
curl -fsSL https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.sh | bash
```

### Was passiert automatisch?
1. Prüft, ob Node.js 20+ vorhanden ist — falls nicht, wird automatisch eine eigene **Node.js 22 LTS Runtime** mit SHA-256-Prüfung direkt in den Benutzerordner geladen (ohne Admin-Rechte).
2. Lädt die neueste Version von Kontakt-Import herunter und installiert sie sauber in `%LOCALAPPDATA%\Kontakt-Import` (Windows) bzw. `~/.kontakt-import` (macOS/Linux).
3. Stellt genau eine Frage: **„Soll ein Desktop-Button erstellt werden? (Ja / Nein)“**
4. Baut die App fertig, richtet Verknüpfungen komplett **ohne Terminal** ein und **öffnet Kontakt-Import direkt automatisch**. Alle späteren Updates erfolgen bequem per 1-Klick direkt in der App (**„Updates prüfen“**).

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