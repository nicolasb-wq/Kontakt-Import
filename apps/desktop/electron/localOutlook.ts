/**
 * @file localOutlook.ts
 * @description Windows-COM-Direktverbindung zu lokal installiertem klassischem Outlook Desktop
 * über eine temporär ausgeführte PowerShell-Brücke.
 *
 * Aufgabe & Wichtigkeit:
 * - Ermöglicht Windows-Anwendern das direkte Auslesen, Abgleichen, Anlegen, Aktualisieren und
 *   Rückgängigmachen von Kontakten im lokalen klassischen Outlook Desktop ohne Azure-App-Registrierung.
 * - Vermeidet fragile native Node-C++-COM-Addons (`winax`) und bleibt durch JSON-Übergabe
 *   mit UTF-8-BOM zu Windows PowerShell 5.1 voll kompatibel.
 * - Isoliert Fehler pro einzelnem Kontakt und unterstützt exaktes 1-Klick-Undo inklusive
 *   gezieltem Leeren zuvor leerer Felder über das `Has-Prop`-Muster.
 *
 * Modul-Zusammenhänge:
 * - Aufgerufen von den `outlook:local-*`-IPC-Handlern in `main.ts`.
 * - Weitergeleitet über `preload.ts` an `graphClient.ts`, `OutlookConnectModal.tsx`,
 *   `SaveStep.tsx` und `HistoryModal.tsx`.
 * - Verwendet die gemeinsamen Kontakt- und Ordnertypen aus `@kontakt-import/shared`.
 */

import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import type { OutlookExistingContact, OutlookFolder } from '@kontakt-import/shared';

const execFileAsync = promisify(execFile);

/** Ergebnis der Verbindungsprüfung mit lokalem Outlook Desktop (`outlook:local-connect`). */
export interface LocalOutlookConnectResult {
  /** Anzeigename des aktuell angemeldeten Outlook-Profils/Nutzers. */
  userName: string;
  /** Primäre SMTP-Adresse des Standardkontos (falls ermittelbar). */
  userEmail: string;
}

/** Einzelner Synchronisationsauftrag für den lokalen Outlook-Sync (`outlook:local-sync`). */
export interface LocalSyncRequestItem {
  /** Gewünschte Operation: Neuanlage oder Aktualisierung eines bestehenden Kontakts. */
  action: 'create' | 'update';
  /** Outlook-`EntryID` des Zielkontakts (erforderlich bei `action === 'update'`). */
  targetEntryId?: string;
  /** Aufbereitetes Kontakt-Payload im Graph-kompatiblen Feldschema aus `graphClient.ts`. */
  payload: Record<string, unknown>;
}

/** Ergebnis eines einzelnen synchronisierten Kontakts inklusive vergebener Outlook-`EntryID`. */
export interface LocalSyncResultItem {
  /** Nullbasierter Index des zugehörigen Auftrags in `LocalSyncRequestItem[]`. */
  index: number;
  /** `true`, falls Speichern im lokalen Outlook erfolgreich war. */
  ok: boolean;
  /** Zugewiesene oder beibehaltene Outlook-`EntryID` für Verlaufs- und Undo-Snapshots. */
  entryId?: string;
  /** Fehlermeldung bei fehlgeschlagener Einzelübertragung. */
  error?: string;
}

/** Gesamtergebnis einer lokalen Outlook-Undo-Operation (`outlook:local-undo`). */
export interface LocalUndoResult {
  /** Anzahl der erfolgreich gelöschten neu angelegten Kontakte. */
  deleted: number;
  /** Anzahl der erfolgreich auf ihren Ausgangszustand zurückgesetzten Kontakte. */
  restored: number;
  /** Liste einzelner Teilfehler (z. B. falls ein Kontakt inzwischen manuell gelöscht wurde). */
  errors: string[];
}

/**
 * Stellt sicher, dass die lokale Outlook-COM-Brücke nur unter Windows gestartet wird.
 * Auf macOS und Linux existiert kein Outlook-COM-Objektmodell und keine `powershell.exe`.
 */
function assertWindows(): void {
  // Plattformprüfung vor dem Spawnen von powershell.exe
  if (process.platform !== 'win32') {
    throw new Error(
      'Lokale Outlook-COM-Direktverbindung wird nur unter Windows mit klassischem Outlook Desktop unterstützt. Auf macOS/Linux bitte "Mit Microsoft-Konto anmelden" nutzen.',
    );
  }
}

/**
 * Eingebettetes PowerShell-COM-Skript zur Kommunikation mit klassischem Outlook Desktop (`Outlook.Application`).
 * Wird von `runOutlookBridge` mit UTF-8-BOM in ein isoliertes Temp-Verzeichnis geschrieben und
 * parametrisiert über `-InputPath` (JSON-Auftrag) aufgerufen.
 * Unterstützte Aktionen in `$req.action`: `connect`, `listFolders`, `createFolder`, `listContacts`, `sync`, `undo`.
 */
const POWERSHELL_SCRIPT = `
param([Parameter(Mandatory=$true)][string]$InputPath)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Verbindet sich mit einer laufenden Outlook-Instanz oder startet klassisches Outlook neu.
function Get-OutlookApp {
  # Zuerst laufende Outlook-Instanz aus der ROT abrufen, um unnoetige Doppelstarts zu vermeiden
  try {
    return [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
  } catch {
    # Falls Outlook noch nicht laeuft, neue COM-Instanz erzeugen; bei "Outlook (new)" klaeren
    try {
      return New-Object -ComObject Outlook.Application
    } catch {
      throw "Lokales klassisches Outlook konnte nicht gestartet werden. Bitte öffne Outlook Desktop unter Windows (neues 'Outlook (new)' unterstützt kein COM – nutze dafür bitte 'Mit Microsoft-Konto anmelden')."
    }
  }
}

# Wandelt ein Outlook-ContactItem-COM-Objekt in ein standardisiertes JSON-Objekt (OutlookExistingContact) um.
function Convert-OutlookContactToObj($item) {
  # Bis zu drei E-Mail-Adressen aus den Outlook-COM-Slots einsammeln
  $emails = @()
  if ($item.Email1Address) { $emails += @{ address = [string]$item.Email1Address; name = [string]$item.Email1DisplayName } }
  if ($item.Email2Address) { $emails += @{ address = [string]$item.Email2Address; name = [string]$item.Email2DisplayName } }
  if ($item.Email3Address) { $emails += @{ address = [string]$item.Email3Address; name = [string]$item.Email3DisplayName } }

  # Geschaeftliche Rufnummern (Slot 1 und 2) in Array zusammenfassen
  $businessPhones = @()
  if ($item.BusinessTelephoneNumber) { $businessPhones += [string]$item.BusinessTelephoneNumber }
  if ($item.Business2TelephoneNumber) { $businessPhones += [string]$item.Business2TelephoneNumber }

  # Private Rufnummern (Slot 1 und 2) in Array zusammenfassen
  $homePhones = @()
  if ($item.HomeTelephoneNumber) { $homePhones += [string]$item.HomeTelephoneNumber }
  if ($item.Home2TelephoneNumber) { $homePhones += [string]$item.Home2TelephoneNumber }

  # Geburtstag auslesen und Outlook-Leerdatum-Sentinel (z. B. 4501-01-01 oder 1601) herausfiltern
  $bday = $null
  try {
    if ($item.Birthday -and $item.Birthday.Year -gt 1601 -and $item.Birthday.Year -lt 4500) {
      $bday = $item.Birthday.ToString("yyyy-MM-dd")
    }
  } catch {}

  # Komma-/Semikolon-getrennte Kategorien in bereinigtes String-Array aufsplitten
  $cats = @()
  if ($item.Categories) {
    $cats = @([string]$item.Categories -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
  }

  # Geschaeftsadresse nur anlegen, wenn mindestens ein Adressbestandteil befuellt ist
  $bizAddr = $null
  if ($item.BusinessAddressStreet -or $item.BusinessAddressCity -or $item.BusinessAddressPostalCode -or $item.BusinessAddressCountry -or $item.BusinessAddressState) {
    $bizAddr = @{
      street = [string]$item.BusinessAddressStreet
      city = [string]$item.BusinessAddressCity
      state = [string]$item.BusinessAddressState
      postalCode = [string]$item.BusinessAddressPostalCode
      countryOrRegion = [string]$item.BusinessAddressCountry
    }
  }

  # Privatadresse nur anlegen, wenn mindestens ein Adressbestandteil befuellt ist
  $homeAddr = $null
  if ($item.HomeAddressStreet -or $item.HomeAddressCity -or $item.HomeAddressPostalCode -or $item.HomeAddressCountry -or $item.HomeAddressState) {
    $homeAddr = @{
      street = [string]$item.HomeAddressStreet
      city = [string]$item.HomeAddressCity
      state = [string]$item.HomeAddressState
      postalCode = [string]$item.HomeAddressPostalCode
      countryOrRegion = [string]$item.HomeAddressCountry
    }
  }

  # Weitere Adresse nur anlegen, wenn mindestens ein Adressbestandteil befuellt ist
  $otherAddr = $null
  if ($item.OtherAddressStreet -or $item.OtherAddressCity -or $item.OtherAddressPostalCode -or $item.OtherAddressCountry -or $item.OtherAddressState) {
    $otherAddr = @{
      street = [string]$item.OtherAddressStreet
      city = [string]$item.OtherAddressCity
      state = [string]$item.OtherAddressState
      postalCode = [string]$item.OtherAddressPostalCode
      countryOrRegion = [string]$item.OtherAddressCountry
    }
  }

  # Einheitliche Rueckgabestruktur analog zu Microsoft Graph Contacts
  return @{
    id = [string]$item.EntryID
    displayName = [string]$item.FullName
    title = if ($item.Title) { [string]$item.Title } else { $null }
    givenName = if ($item.FirstName) { [string]$item.FirstName } else { $null }
    middleName = if ($item.MiddleName) { [string]$item.MiddleName } else { $null }
    surname = if ($item.LastName) { [string]$item.LastName } else { $null }
    nickName = if ($item.NickName) { [string]$item.NickName } else { $null }
    companyName = if ($item.CompanyName) { [string]$item.CompanyName } else { $null }
    department = if ($item.Department) { [string]$item.Department } else { $null }
    jobTitle = if ($item.JobTitle) { [string]$item.JobTitle } else { $null }
    profession = if ($item.Profession) { [string]$item.Profession } else { $null }
    officeLocation = if ($item.OfficeLocation) { [string]$item.OfficeLocation } else { $null }
    spouseName = if ($item.Spouse) { [string]$item.Spouse } else { $null }
    emailAddresses = $emails
    mobilePhone = if ($item.MobileTelephoneNumber) { [string]$item.MobileTelephoneNumber } else { $null }
    businessPhones = $businessPhones
    homePhones = $homePhones
    businessAddress = $bizAddr
    homeAddress = $homeAddr
    otherAddress = $otherAddr
    businessHomePage = if ($item.BusinessHomePage) { [string]$item.BusinessHomePage } else { $null }
    birthday = $bday
    personalNotes = if ($item.Body) { [string]$item.Body } else { $null }
    categories = $cats
  }
}

# Hilfsfunktion zur sicheren Pruefung, ob eine JSON-Eigenschaft explizit (auch als null) vorhanden ist.
function Has-Prop($obj, [string]$name) {
  return ($null -ne $obj -and $null -ne $obj.PSObject.Properties[$name])
}

# Konvertiert null sicher in einen leeren String, um Felder in Outlook-COM gezielt zu leeren.
function Get-Str($val) {
  if ($null -eq $val) { return '' }
  return [string]$val
}

# Uebertraegt alle Kontaktfelder (inklusive explizitem Leeren bei Undo-Snapshots) auf ein Outlook-ContactItem.
function Apply-PayloadToContact($item, $p) {
  # Skalare Textfelder bei Vorhandensein (auch null/leer) exakt setzen
  if (Has-Prop $p 'title') { $item.Title = Get-Str $p.title }
  if (Has-Prop $p 'givenName') { $item.FirstName = Get-Str $p.givenName }
  if (Has-Prop $p 'middleName') { $item.MiddleName = Get-Str $p.middleName }
  if (Has-Prop $p 'surname') { $item.LastName = Get-Str $p.surname }
  if (Has-Prop $p 'nickName') { try { $item.NickName = Get-Str $p.nickName } catch {} }
  # Vollstaendigen Anzeigenamen ("Vorname Nachname") direkt in FullName, FileAs und Subject schreiben,
  # damit Outlook ihn sofort in der Kontaktliste anzeigt (nicht erst nach dem Oeffnen des Kontakts)
  $nameParts = @()
  if (Has-Prop $p 'givenName') { $gVal = (Get-Str $p.givenName).Trim(); if ($gVal) { $nameParts += $gVal } }
  if (Has-Prop $p 'middleName') { $mVal = (Get-Str $p.middleName).Trim(); if ($mVal) { $nameParts += $mVal } }
  if (Has-Prop $p 'surname') { $sVal = (Get-Str $p.surname).Trim(); if ($sVal) { $nameParts += $sVal } }
  $computedFullName = ($nameParts -join ' ').Trim()
  if (-not $computedFullName -and (Has-Prop $p 'displayName')) { $computedFullName = (Get-Str $p.displayName).Trim() }
  $fileAsVal = if (Has-Prop $p 'fileAs' -and (Get-Str $p.fileAs).Trim()) { (Get-Str $p.fileAs).Trim() } else { $computedFullName }
  if ($computedFullName) {
    try { $item.FullName = $computedFullName } catch {}
    try { $item.Subject = $computedFullName } catch {}
  }
  if ($fileAsVal) {
    try { $item.FileAs = $fileAsVal } catch {}
  }
  if (Has-Prop $p 'companyName') { $item.CompanyName = Get-Str $p.companyName }
  if (Has-Prop $p 'department') { $item.Department = Get-Str $p.department }
  if (Has-Prop $p 'jobTitle') { $item.JobTitle = Get-Str $p.jobTitle }
  if (Has-Prop $p 'profession') { try { $item.Profession = Get-Str $p.profession } catch {} }
  if (Has-Prop $p 'officeLocation') { try { $item.OfficeLocation = Get-Str $p.officeLocation } catch {} }
  if (Has-Prop $p 'spouseName') { try { $item.Spouse = Get-Str $p.spouseName } catch {} }
  if (Has-Prop $p 'businessHomePage') { $item.BusinessHomePage = Get-Str $p.businessHomePage }
  if (Has-Prop $p 'personalNotes') { $item.Body = Get-Str $p.personalNotes }
  if (Has-Prop $p 'mobilePhone') { $item.MobileTelephoneNumber = Get-Str $p.mobilePhone }

  # Bis zu drei E-Mail-Slots inklusive SMTP-Adresstyp und Anzeigename aktualisieren oder leeren
  if (Has-Prop $p 'emailAddresses') {
    $emArr = if ($null -eq $p.emailAddresses) { @() } else { @($p.emailAddresses) }
    $fallbackName = Get-Str $p.displayName
    # Alle drei Outlook-E-Mail-Slots (1..3) deterministisch setzen oder bei fehlendem Eintrag leeren
    for ($slot = 1; $slot -le 3; $slot++) {
      $entry = if ($emArr.Count -ge $slot) { $emArr[$slot - 1] } else { $null }
      $addrVal = if ($null -ne $entry -and $entry.address) { [string]$entry.address } else { '' }
      # Anzeigename nur bei befuellter Adresse setzen, sonst leer raeumen
      $nameVal = if ($addrVal) { if ($entry.name) { [string]$entry.name } else { $fallbackName } } else { '' }
      $typeVal = if ($addrVal) { 'SMTP' } else { '' }
      # Passenden COM-Slot (Email1..Email3) befuellen; Schreibschutz bei Sondertypen defensiv abfangen
      if ($slot -eq 1) {
        $item.Email1Address = $addrVal
        try { $item.Email1AddressType = $typeVal } catch {}
        try { $item.Email1DisplayName = $nameVal } catch {}
      } elseif ($slot -eq 2) {
        $item.Email2Address = $addrVal
        try { $item.Email2AddressType = $typeVal } catch {}
        try { $item.Email2DisplayName = $nameVal } catch {}
      } else {
        $item.Email3Address = $addrVal
        try { $item.Email3AddressType = $typeVal } catch {}
        try { $item.Email3DisplayName = $nameVal } catch {}
      }
    }
  }

  # Geschaeftliche Telefonnummern (Slot 1 & 2) aktualisieren oder leeren
  if (Has-Prop $p 'businessPhones') {
    $bpArr = if ($null -eq $p.businessPhones) { @() } else { @($p.businessPhones) }
    $item.BusinessTelephoneNumber = if ($bpArr.Count -ge 1 -and $null -ne $bpArr[0]) { [string]$bpArr[0] } else { '' }
    $item.Business2TelephoneNumber = if ($bpArr.Count -ge 2 -and $null -ne $bpArr[1]) { [string]$bpArr[1] } else { '' }
  }

  # Private Telefonnummern (Slot 1 & 2) aktualisieren oder leeren
  if (Has-Prop $p 'homePhones') {
    $hpArr = if ($null -eq $p.homePhones) { @() } else { @($p.homePhones) }
    $item.HomeTelephoneNumber = if ($hpArr.Count -ge 1 -and $null -ne $hpArr[0]) { [string]$hpArr[0] } else { '' }
    $item.Home2TelephoneNumber = if ($hpArr.Count -ge 2 -and $null -ne $hpArr[1]) { [string]$hpArr[1] } else { '' }
  }

  # Geschaeftsadresse setzen oder komplett zuruecksetzen
  if (Has-Prop $p 'businessAddress') {
    $ba = $p.businessAddress
    # Bei null alle Teilfelder aktiv loeschen, sonst uebergebene Adresszeilen schreiben
    if ($null -eq $ba) {
      $item.BusinessAddressStreet = ''
      $item.BusinessAddressCity = ''
      $item.BusinessAddressState = ''
      $item.BusinessAddressPostalCode = ''
      $item.BusinessAddressCountry = ''
    } else {
      $item.BusinessAddressStreet = Get-Str $ba.street
      $item.BusinessAddressCity = Get-Str $ba.city
      $item.BusinessAddressState = Get-Str $ba.state
      $item.BusinessAddressPostalCode = Get-Str $ba.postalCode
      $item.BusinessAddressCountry = Get-Str $ba.countryOrRegion
    }
  }

  # Privatadresse setzen oder komplett zuruecksetzen
  if (Has-Prop $p 'homeAddress') {
    $ha = $p.homeAddress
    # Bei null alle Teilfelder aktiv loeschen, sonst uebergebene Adresszeilen schreiben
    if ($null -eq $ha) {
      $item.HomeAddressStreet = ''
      $item.HomeAddressCity = ''
      $item.HomeAddressState = ''
      $item.HomeAddressPostalCode = ''
      $item.HomeAddressCountry = ''
    } else {
      $item.HomeAddressStreet = Get-Str $ha.street
      $item.HomeAddressCity = Get-Str $ha.city
      $item.HomeAddressState = Get-Str $ha.state
      $item.HomeAddressPostalCode = Get-Str $ha.postalCode
      $item.HomeAddressCountry = Get-Str $ha.countryOrRegion
    }
  }

  # Sonstige Adresse setzen oder komplett zuruecksetzen
  if (Has-Prop $p 'otherAddress') {
    $oa = $p.otherAddress
    # Bei null alle Teilfelder aktiv loeschen, sonst uebergebene Adresszeilen schreiben
    if ($null -eq $oa) {
      $item.OtherAddressStreet = ''
      $item.OtherAddressCity = ''
      $item.OtherAddressState = ''
      $item.OtherAddressPostalCode = ''
      $item.OtherAddressCountry = ''
    } else {
      $item.OtherAddressStreet = Get-Str $oa.street
      $item.OtherAddressCity = Get-Str $oa.city
      $item.OtherAddressState = Get-Str $oa.state
      $item.OtherAddressPostalCode = Get-Str $oa.postalCode
      $item.OtherAddressCountry = Get-Str $oa.countryOrRegion
    }
  }

  # Geburtstag parsen (inkl. ISO-Zeitstempel wie YYYY-MM-DDTHH:mm:ssZ) oder per Sentinel 4501-01-01 leeren
  if (Has-Prop $p 'birthday') {
    $bdayStr = Get-Str $p.birthday
    # Gueltiges ISO-Datum sicher mit InvariantCulture parsen; bei Leerstring Sentinel-Datum setzen
    if ($bdayStr -match '^(\\d{4}-\\d{2}-\\d{2})(?:T.*)?$') {
      try {
        $item.Birthday = [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
      } catch {}
    } elseif ($bdayStr -eq '') {
      try {
        $item.Birthday = [datetime]::new(4501, 1, 1)
      } catch {}
    }
  }

  # Kategorien setzen oder bei leerem Array/null leeren
  if (Has-Prop $p 'categories') {
    $item.Categories = if ($null -eq $p.categories) { '' } else { (@($p.categories) -join ', ') }
  }
}

# Eingabe-JSON laden und Outlook MAPI-Namespace sowie Standard-Kontakteordner (Typ 10) oeffnen
$rawInput = Get-Content -Path $InputPath -Raw -Encoding UTF8
$req = $rawInput | ConvertFrom-Json

$outlook = Get-OutlookApp
$ns = $outlook.GetNamespace("MAPI")
$defaultContacts = $ns.GetDefaultFolder(10)

# Je nach angeforderter Bridge-Aktion die passende Outlook-COM-Operation ausfuehren
switch ($req.action) {
  # Aktion 1: Aktuelles Outlook-Profil samt Anzeigenamen und primaerer SMTP-Adresse ermitteln
  "connect" {
    $userName = "Lokales Outlook"
    $userEmail = ""
    # Zuerst ueber CurrentUser / ExchangeUser versuchen
    try {
      $curr = $ns.CurrentUser
      if ($curr -and $curr.Name) { $userName = [string]$curr.Name }
      if ($curr -and $curr.AddressEntry) {
        try {
          $exUser = $curr.AddressEntry.GetExchangeUser()
          if ($exUser -and $exUser.PrimarySmtpAddress) { $userEmail = [string]$exUser.PrimarySmtpAddress }
        } catch {}
        if (-not $userEmail -and $curr.Address -match '@') { $userEmail = [string]$curr.Address }
      }
    } catch {}
    # Fallback auf das erste eingerichtete Outlook-Konto, falls ExchangeUser leer blieb
    if (-not $userEmail) {
      try {
        if ($ns.Accounts -and $ns.Accounts.Count -ge 1) {
          $acc = $ns.Accounts.Item(1)
          if ($acc.SmtpAddress) { $userEmail = [string]$acc.SmtpAddress }
          if ((-not $userName -or $userName -eq "Lokales Outlook") -and $acc.DisplayName) {
            $userName = [string]$acc.DisplayName
          }
        }
      } catch {}
    }
    $out = @{ userName = $userName; userEmail = $userEmail }
    $out | ConvertTo-Json -Depth 6 -Compress
  }

  # Aktion 2: Standardordner plus alle direkten Kontakt-Unterordner (DefaultItemType -eq 2) auflisten
  "listFolders" {
    $folders = @(@{ id = "default"; displayName = "Kontakte (Standardordner)"; isDefault = $true })
    # Unterordner filtern und nur reine Kontaktordner zur Auswahl anbieten
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.DefaultItemType -eq 2) {
        $folders += @{ id = [string]$sub.EntryID; displayName = [string]$sub.Name; isDefault = $false }
      }
    }
    ConvertTo-Json -InputObject $folders -Depth 4 -Compress
  }

  # Aktion 3: Kontakt-Unterordner anhand des Namens wiederfinden oder neu anlegen
  "createFolder" {
    $targetName = [string]$req.displayName
    $existing = $null
    # Vorhandene Unterordner durchsuchen, um Duplikate beim Ordnernamen zu vermeiden
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.Name -eq $targetName) { $existing = $sub; break }
    }
    # Nur anlegen, wenn kein gleichnamiger Unterordner gefunden wurde
    if (-not $existing) {
      $existing = $defaultContacts.Folders.Add($targetName, 10)
    }
    $out = @{ id = [string]$existing.EntryID; displayName = [string]$existing.Name }
    $out | ConvertTo-Json -Depth 4 -Compress
  }

  # Aktion 4: Alle lokalen Kontakte fuer Dubletten-Erkennung und Smart-Merge auslesen
  "listContacts" {
    $result = New-Object System.Collections.ArrayList
    $targetFolders = @($defaultContacts)
    # Unterordner vom Typ Kontakt (DefaultItemType -eq 2) ebenfalls einlesen
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.DefaultItemType -eq 2) { $targetFolders += $sub }
    }
    # Alle gesammelten Kontaktordner bis zum Safety-Cap von 10.000 Kontakten durchlaufen
    foreach ($fld in $targetFolders) {
      # Einzelne Elemente des Ordners iterieren
      foreach ($item in $fld.Items) {
        if ($result.Count -ge 10000) { break }
        # Nur echte ContactItems (Class 40), keine Verteilerlisten uebernehmen
        if ($item.Class -eq 40) {
          [void]$result.Add((Convert-OutlookContactToObj $item))
        }
      }
      if ($result.Count -ge 10000) { break }
    }
    ConvertTo-Json -InputObject $result.ToArray() -Depth 8 -Compress
  }

  # Aktion 5: Kontakte einzeln im Zielordner erstellen oder ueber EntryID aktualisieren
  "sync" {
    $targetFolder = $defaultContacts
    # Explizit gewaehlten Zielordner aufloesen und bei ungueltiger ID hart abbrechen
    if ($req.folderId -and [string]$req.folderId -ne "default") {
      try {
        $targetFolder = $ns.GetFolderFromID([string]$req.folderId)
      } catch {
        throw "Zielordner mit ID '$($req.folderId)' konnte im lokalen Outlook nicht geoeffnet werden: $($_.Exception.Message)"
      }
      if (-not $targetFolder) {
        throw "Zielordner mit ID '$($req.folderId)' existiert im lokalen Outlook nicht."
      }
    }

    $results = @()
    $idx = 0
    # Kontakte einzeln anlegen oder aktualisieren, damit Teilfehler sauber protokolliert werden
    foreach ($entry in $req.items) {
      # Einzelkontakt gekapselt verarbeiten, damit ein Fehler nicht den restlichen Batch abbricht
      try {
        # Update bei vorhandener targetEntryId, sonst neuen Outlook-Kontakt (Item-Typ 2) im Zielordner anlegen
        if ($entry.action -eq "update" -and $entry.targetEntryId) {
          $contactItem = $ns.GetItemFromID([string]$entry.targetEntryId)
          Apply-PayloadToContact $contactItem $entry.payload
          $contactItem.Save()
          $results += @{ index = $idx; ok = $true; entryId = [string]$contactItem.EntryID }
        } else {
          $contactItem = $targetFolder.Items.Add(2)
          Apply-PayloadToContact $contactItem $entry.payload
          $contactItem.Save()
          $results += @{ index = $idx; ok = $true; entryId = [string]$contactItem.EntryID }
        }
      } catch {
        $results += @{ index = $idx; ok = $false; error = $_.Exception.Message }
      }
      $idx++
    }
    ConvertTo-Json -InputObject $results -Depth 6 -Compress
  }

  # Aktion 6: Undo-Vorgang (neu erstellte Kontakte loeschen, aktualisierte per Snapshot wiederherstellen)
  "undo" {
    $deleted = 0
    $restored = 0
    $errors = @()
    # Neu angelegte Kontakte anhand ihrer EntryID wieder loeschen
    foreach ($id in $req.deleteIds) {
      try {
        $item = $ns.GetItemFromID([string]$id)
        if ($item) { $item.Delete(); $deleted++ }
      } catch {
        $errors += $_.Exception.Message
      }
    }
    # Aktualisierte Kontakte auf ihren exakten Ausgangszustand zuruecksetzen
    foreach ($snap in $req.restoreItems) {
      try {
        $item = $ns.GetItemFromID([string]$snap.entryId)
        if ($item) {
          Apply-PayloadToContact $item $snap.payload
          $item.Save()
          $restored++
        }
      } catch {
        $errors += $_.Exception.Message
      }
    }
    $out = @{ deleted = $deleted; restored = $restored; errors = $errors }
    $out | ConvertTo-Json -Depth 6 -Compress
  }
}
`;

/**
 * Schreibt das PowerShell-Skript samt JSON-Anfrage mit UTF-8-BOM in einen sicheren Temp-Ordner,
 * führt `powershell.exe` ohne sichtbares Fenster aus, parst das JSON-Ergebnis und räumt danach auf.
 * @param payload Aktions-Payload für die Outlook-COM-Brücke.
 * @returns Geparstes JSON-Ergebnis der PowerShell-Ausgabe.
 */
async function runOutlookBridge<T>(payload: Record<string, unknown>): Promise<T> {
  assertWindows();
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ki-outlook-'));
  const scriptPath = path.join(tmpDir, 'bridge.ps1');
  const inputPath = path.join(tmpDir, 'input.json');

  // Skript und Eingabedaten temporär schreiben, ausführen und bei Erfolg wie Fehler sauber abbauen
  try {
    // UTF-8-BOM erforderlich, damit Windows PowerShell 5.1 Umlaute und Sonderzeichen korrekt liest
    await fs.writeFile(scriptPath, `\uFEFF${POWERSHELL_SCRIPT}`, 'utf8');
    await fs.writeFile(inputPath, `\uFEFF${JSON.stringify(payload)}`, 'utf8');

    const { stdout } = await execFileAsync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-WindowStyle',
        'Hidden',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        scriptPath,
        '-InputPath',
        inputPath,
      ],
      {
        maxBuffer: 25 * 1024 * 1024,
        windowsHide: true,
        timeout: 90000,
      },
    );

    const trimmed = stdout.trim();
    // Leere Ausgabe (z. B. komplett leerer Kontaktordner) als leere Liste behandeln
    if (!trimmed) {
      return [] as unknown as T;
    }
    return JSON.parse(trimmed) as T;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(`Lokales Outlook nicht erreichbar: ${msg}`);
  } finally {
    // Temporäre Brücke und JSON-Eingabedatei immer restlos entfernen
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/**
 * Prüft die Verbindung zum lokalen klassischen Outlook und liest Benutzername sowie E-Mail-Adresse aus.
 * @returns Benutzerinformationen für die Anzeige in `Header.tsx` und `SaveStep.tsx`.
 */
export async function connectLocalOutlook(): Promise<LocalOutlookConnectResult> {
  return await runOutlookBridge<LocalOutlookConnectResult>({ action: 'connect' });
}

/**
 * Listet Standard- und Unter-Kontaktordner im lokalen Outlook auf.
 * Vereinheitlicht die PowerShell-Einzelobjekt-Rückgabe immer auf ein Array.
 * @returns Array aller gefundenen Kontaktordner.
 */
export async function listLocalOutlookFolders(): Promise<OutlookFolder[]> {
  const raw = await runOutlookBridge<OutlookFolder | OutlookFolder[]>({ action: 'listFolders' });
  // PowerShell ConvertTo-Json gibt bei genau einem Ordner ein Einzelobjekt statt Array zurück
  return Array.isArray(raw) ? raw : [raw];
}

/**
 * Erstellt oder findet einen Kontakt-Unterordner im lokalen Outlook.
 * @param displayName Gewünschter Anzeigename des Zielordners.
 * @returns Gefundener oder neu angelegter Ordner inklusive `EntryID`.
 */
export async function createLocalOutlookFolder(displayName: string): Promise<OutlookFolder> {
  return await runOutlookBridge<OutlookFolder>({ action: 'createFolder', displayName });
}

/**
 * Lädt bestehende lokale Outlook-Kontakte für Smart-Merge-Abgleich und Backup-Export (`graphClient.ts`).
 * @returns Normiertes Array bestehender Outlook-Kontakte (leer, falls keine vorhanden).
 */
export async function listLocalOutlookContacts(): Promise<OutlookExistingContact[]> {
  const raw = await runOutlookBridge<OutlookExistingContact | OutlookExistingContact[]>({
    action: 'listContacts',
  });
  // PowerShell-ConvertTo-Json liefert bei 1 Element ein Objekt statt Array -> einheitlich als Array zurückgeben
  return Array.isArray(raw) ? raw : raw ? [raw] : [];
}

/**
 * Erstellt oder aktualisiert Kontakte im gewählten lokalen Outlook-Ordner.
 * @param params Zielordner-ID und Liste der Sync-Einträge.
 * @returns Einzelergebnisse pro Index inklusive neuer/aktualisierter `EntryID`.
 */
export async function syncLocalOutlookContacts(params: {
  folderId: string;
  items: LocalSyncRequestItem[];
}): Promise<LocalSyncResultItem[]> {
  // Nichts ausführen, wenn die Übergabeliste leer ist
  if (params.items.length === 0) return [];
  const raw = await runOutlookBridge<LocalSyncResultItem | LocalSyncResultItem[]>({
    action: 'sync',
    folderId: params.folderId,
    items: params.items,
  });
  // Einzelrückgabe aus ConvertTo-Json ebenfalls sauber in ein Array verpacken
  return Array.isArray(raw) ? raw : [raw];
}

/**
 * Macht einen lokalen Outlook-Sync rückgängig (löscht neu angelegte Kontakte und stellt Snapshots wieder her).
 * @param params Zu löschende EntryIDs und wiederherzustellende Snapshot-Payloads.
 * @returns Zusammenfassung gelöschter, wiederhergestellter und fehlgeschlagener Einträge.
 */
export async function undoLocalOutlookSync(params: {
  deleteIds: string[];
  restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
}): Promise<LocalUndoResult> {
  return await runOutlookBridge<LocalUndoResult>({
    action: 'undo',
    deleteIds: params.deleteIds,
    restoreItems: params.restoreItems,
  });
}

