# Kontakt-Import

Desktop-Software für **Windows (`.exe`) & macOS (`.pkg` / `.dmg`)** sowie eine moderne **Download-Webseite (`apps/web`)** zum schnellen Einlesen, Bereinigen, Gruppieren, Smart-Mergen und **1-Klick-Speichern beliebiger Kontaktdateien direkt in Microsoft Outlook** – ohne manuellen Outlook-Import-Assistenten und ohne Terminal.

## Funktionsumfang

- **Zero-Friction-Download & Installation:**
  - Moderne Download-Webseite (`apps/web`) mit automatischer Betriebssystem-Erkennung (Windows / macOS) und 1-Klick-Download.
  - **Windows 1-Fenster-Setup (`Kontakt-Import-Setup-1.0.0.exe`)**: Genau eine Abfrage (*„Soll ein Desktop-Button erstellt werden? Ja / Nein“*), danach stille Hintergrund-Installation ohne Admin-Rechte und ohne Terminal – öffnet die App anschließend automatisch.
  - **macOS (`Kontakt-Import-1.0.0.pkg` / `.dmg`)**: Inkl. Desktop-Alias-Abfrage und automatischem App-Start nach der Installation.
  - **Auto-Updater (`electron-updater`)** und vorbereitete **Code-Signing-Hooks** (Windows Authenticode / Apple Notarization).
- **100 % offline verarbeitete Formate (lokal & unsichtbar in der App):**
  - Excel (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`) mit Tabellenblatt-Auswahl (Sheet Picker), CSV/TSV (inkl. automatischer Windows-1252-/Umlaut-Reparatur & CSV ohne Kopfzeile), vCard (`.vcf`), Thunderbird LDIF (`.ldif`), JSON, PDF, Word (`.docx`), TXT sowie QR-Codes (`BEGIN:VCARD` / `MECARD:`) auf Visitenkarten-Bildern.
  - Interaktives **Spalten-Mapping** mit speicherbaren Vorlagen und Presets (Outlook, Google Contacts alt/neu, HubSpot, Salesforce).
  - **Ordner-Import** (ganze Verzeichnisse) + herunterladbare Muster-Excel & Muster-CSV + optionaler **Outlook-Postfach-Signatur-Scan**.
  - **KI-Vision im Backend (optional):** Für fotografierte Visitenkarten ohne QR-Code.
- **Sicherheit, Sortieren & Smart-Merge:**
  - **Feld-für-Feld Smart-Merge** bei Outlook-Duplikaten inkl. Vorher/Nachher-Vorschau (bestehende Outlook-Daten gehen nie verloren).
  - **Automatisches Backup & 1-Klick-Undo (Rückgängig)** vor jedem Outlook-Sync + **Import-Verlauf** + **Komplett-Backup des Outlook-Adressbuchs**.
  - Sortierbare Tabelle, Firmengruppierung, **Outlook-Kontaktkarten-Ansicht**, Massenaktionen (Bulk-Kategorien, Junk-Filter, globale Duplikat-Regeln) und Standard-Landesvorwahl (`+49`, `+43`, `+41`, `+1`).
- **Speichern & Exportieren:**
  - **Hauptweg:** 1-Klick-Sync über **Microsoft Graph API** mit Auswahl oder direkter Neuanlage von **Outlook-Zielordnern** & **Kategorien** (inkl. Demo-Modus).
  - **Fallback & Export-Zentrale:** E-Mail-Versand (Resend/SMTP) plus lokaler Export als **vCard 2.1 / 3.0 / 4.0**, **Einzel-vCards als `.zip`**, **Excel (`.xlsx`)**, **Outlook-CSV**, **Google-CSV**, **Thunderbird (`.ldif`)** und **druckbare PDF-Kontaktliste**.

---

## Projektstruktur (Monorepo)

```text
├── packages/shared   # Typen, Encoding-Reparatur, Table-Inspector, Parser (Excel/CSV/vCard/LDIF/MECARD), Smart-Merge, Exporter
├── apps/backend      # Node.js/Express-API (KI-Vision für Fotos & E-Mail-Versand, Rate-Limiting)
├── apps/desktop      # Electron + React + Tailwind Desktop-App inkl. Offline-PDF/Word/QR-Engine & Custom NSIS/PKG Installer
└── apps/web          # Download-Landingpage (DE/EN, Hell/Dunkel, OS-Erkennung, DSGVO-Trust & FAQ)
```

---

## Lokale Entwicklung & Tests

```bash
# 1. Abhängigkeiten installieren
npm install

# 2. Umgebungsvariablen anlegen (optional für KI-Vision, E-Mail & Microsoft-Login)
cp .env.example .env

# 3. Alles bauen, prüfen & testen
npm run build
npm run typecheck
npm test

# 4. Download-Webseite lokal starten (Port 5174)
npm run dev:landing

# 5. Desktop-App lokal starten
npm run dev:desktop

# Optional: Backend starten (nur für KI-Vision-Fotos & E-Mail-Fallback)
npm run dev:backend
```

---

## Fertige Installer lokal bauen (Windows & macOS)

```bash
# Windows 1-Fenster-Setup (.exe) bauen
npm run build:installer:win

# macOS Installer (.pkg & .dmg) bauen (auf macOS)
npm run build:installer:mac
```

Die fertigen Installer landen unter `release/`:
- `release/Kontakt-Import-Setup-1.0.0.exe`
- `release/Kontakt-Import-1.0.0.pkg`
- `release/Kontakt-Import-1.0.0.dmg`

Lege diese Dateien anschließend einfach in `apps/web/public/downloads/` ab (oder hinterlege externe Download-URLs in `.env` über `VITE_DOWNLOAD_WIN_URL` / `VITE_DOWNLOAD_MAC_PKG_URL` / `VITE_DOWNLOAD_MAC_DMG_URL`) und deploye `apps/web` (`npm run build:web`).

### Code-Signing (optional gegen SmartScreen / Gatekeeper)
- **Windows:** `CSC_LINK` (Pfad/Base64 zu deinem `.pfx`-Zertifikat) und `CSC_KEY_PASSWORD` vor dem Build setzen.
- **macOS:** `APPLE_ID`, `APPLE_APP_SPECIFIC_PASSWORD` und `APPLE_TEAM_ID` vor dem Build setzen (`apps/desktop/scripts/notarize.cjs` wird automatisch ausgeführt).

---

## Microsoft Entra ID (Azure) Einrichtung für Live-Outlook-Sync

1. Im [Microsoft Entra Admin Center](https://entra.microsoft.com/) eine neue **App-Registrierung** anlegen (*Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten*).
2. Unter **Authentifizierung** → Plattform **Mobile und Desktopanwendungen** hinzufügen und als Redirect-URI `http://localhost:45892/callback` eintragen.
3. Unter **API-Berechtigungen** (Microsoft Graph, delegiert) hinzufügen: `User.Read`, `Contacts.ReadWrite`, `Mail.Read`, `offline_access`.
4. Die **Anwendungs-ID (Client)** als `VITE_MICROSOFT_CLIENT_ID` in `apps/desktop/.env` eintragen.