# Kontakt-Import

Desktop-Software für **Windows (`.exe`) & macOS (`.dmg`)** zum schnellen Einlesen, Bereinigen, Gruppieren und **1-Klick-Speichern beliebiger Kontaktdateien direkt in Microsoft Outlook** – ohne manuellen Outlook-Import-Assistenten.

## Funktionsumfang

- **Hybrid-Verarbeitung (DSGVO-freundlich):**
  - **100 % lokal:** Excel (`.xlsx`, `.xls`), CSV/TSV, vCard (`.vcf`), JSON.
  - **KI-gestützt über das Backend:** PDF, Word (`.docx`), Freitext / Copy & Paste (z. B. E-Mail-Signaturen) sowie Fotos/Visitenkarten (`.jpg`, `.png`, `.webp`) – mit lokalem Heuristik-Fallback zum sofortigen Testen ohne API-Key.
- **Sortieren, Prüfen & Bereinigen:**
  - Erweiterte Outlook-Kontaktfelder (Titel, Vor-/Zweit-/Nachname, Firma, Abteilung, Position, mehrere E-Mails, mehrere Telefonnummern nach Typ, mehrere Adressen, Geburtstag, Website, Kategorien, Notizen).
  - Automatische Normalisierung (Namen trennen, Telefonnummern & Daten vereinheitlichen).
  - Gruppierung nach Firma + Suche.
  - **Duplikat-Erkennung** innerhalb der hochgeladenen Dateien **und** gegen bestehende Outlook-Kontakte mit individueller Wahl (*Überspringen*, *Aktualisieren*, *Neu anlegen*).
- **Speichern in einem Klick:**
  - **Hauptweg:** Direkt-Sync über **Microsoft Graph API** (OAuth 2.0 PKCE) mit Auswahl von **Outlook-Zielordner** und **Kategorien/Tags** (inkl. Demo-Modus zum Testen ohne Azure-Einrichtung).
  - **Fallback:** Versand als Sammel-vCard (`.vcf`) per E-Mail über das Backend sowie direkter lokaler Export als `.vcf` oder Outlook-`.csv`.
- **UI:** Moderner 3-Schritt-Assistent im Microsoft-Fluent-Design, **Deutsch & Englisch** umschaltbar, **Hell- & Dunkelmodus**.

---

## Projektstruktur (Monorepo)

```text
├── packages/shared   # Typen, lokale Parser (Excel/CSV/vCard/JSON/Heuristik), Normalisierung, Duplikat-Engine, Exporter
├── apps/backend      # Node.js/Express-API (KI-Extraktion, PDF/Word-Auslese, Resend/SMTP-E-Mail-Fallback, Rate-Limiting)
└── apps/desktop      # Electron + React + TypeScript + Tailwind Desktop-App (Windows & macOS)
```

---

## Lokale Entwicklung

```bash
# 1. Abhängigkeiten installieren
npm install

# 2. Umgebungsvariablen anlegen (optional für KI, E-Mail & Microsoft-Login)
cp .env.example .env

# 3. Alles bauen & testen
npm run build
npm test

# 4. Backend starten (Port 4000)
npm run dev:backend

# 5. Desktop-App starten (in zweitem Terminal)
npm run dev:desktop
```

## Installer für Windows & macOS bauen

```bash
# Windows Installer (.exe / NSIS)
npm --workspace=@kontakt-import/desktop run package:win

# macOS Installer (.dmg)
npm --workspace=@kontakt-import/desktop run package:mac
```

Die fertigen Installer landen im Ordner `release/`.

---

## Microsoft Entra ID (Azure) Einrichtung für Live-Outlook-Sync

1. Im [Microsoft Entra Admin Center](https://entra.microsoft.com/) eine neue **App-Registrierung** anlegen (*Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten*).
2. Unter **Authentifizierung** → Plattform **Mobile und Desktopanwendungen** hinzufügen und als Redirect-URI `http://localhost:45892/callback` eintragen.
3. Unter **API-Berechtigungen** (Microsoft Graph, delegiert) hinzufügen: `User.Read`, `Contacts.ReadWrite`, `offline_access`.
4. Die **Anwendungs-ID (Client)** als `VITE_MICROSOFT_CLIENT_ID` in `apps/desktop/.env` eintragen.