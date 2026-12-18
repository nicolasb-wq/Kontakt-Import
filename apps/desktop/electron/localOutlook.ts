import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import type { OutlookExistingContact, OutlookFolder } from '@kontakt-import/shared';

const execFileAsync = promisify(execFile);

export interface LocalOutlookConnectResult {
  userName: string;
  userEmail: string;
}

export interface LocalSyncRequestItem {
  action: 'create' | 'update';
  targetEntryId?: string;
  payload: Record<string, unknown>;
}

export interface LocalSyncResultItem {
  index: number;
  ok: boolean;
  entryId?: string;
  error?: string;
}

export interface LocalUndoResult {
  deleted: number;
  restored: number;
  errors: string[];
}

function assertWindows(): void {
  if (process.platform !== 'win32') {
    throw new Error(
      'Lokale Outlook-COM-Direktverbindung wird nur unter Windows mit klassischem Outlook Desktop unterstützt. Auf macOS/Linux bitte "Mit Microsoft-Konto anmelden" nutzen.',
    );
  }
}

const POWERSHELL_SCRIPT = `
param([Parameter(Mandatory=$true)][string]$InputPath)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Get-OutlookApp {
  try {
    return [Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
  } catch {
    try {
      return New-Object -ComObject Outlook.Application
    } catch {
      throw "Lokales klassisches Outlook konnte nicht gestartet werden. Bitte öffne Outlook Desktop unter Windows (neues 'Outlook (new)' unterstützt kein COM – nutze dafür bitte 'Mit Microsoft-Konto anmelden')."
    }
  }
}

function Convert-OutlookContactToObj($item) {
  $emails = @()
  if ($item.Email1Address) { $emails += @{ address = [string]$item.Email1Address; name = [string]$item.Email1DisplayName } }
  if ($item.Email2Address) { $emails += @{ address = [string]$item.Email2Address; name = [string]$item.Email2DisplayName } }
  if ($item.Email3Address) { $emails += @{ address = [string]$item.Email3Address; name = [string]$item.Email3DisplayName } }

  $businessPhones = @()
  if ($item.BusinessTelephoneNumber) { $businessPhones += [string]$item.BusinessTelephoneNumber }
  if ($item.Business2TelephoneNumber) { $businessPhones += [string]$item.Business2TelephoneNumber }

  $homePhones = @()
  if ($item.HomeTelephoneNumber) { $homePhones += [string]$item.HomeTelephoneNumber }
  if ($item.Home2TelephoneNumber) { $homePhones += [string]$item.Home2TelephoneNumber }

  $bday = $null
  try {
    if ($item.Birthday -and $item.Birthday.Year -gt 1601 -and $item.Birthday.Year -lt 4500) {
      $bday = $item.Birthday.ToString("yyyy-MM-dd")
    }
  } catch {}

  $cats = @()
  if ($item.Categories) {
    $cats = @([string]$item.Categories -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
  }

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

  return @{
    id = [string]$item.EntryID
    displayName = [string]$item.FullName
    title = if ($item.Title) { [string]$item.Title } else { $null }
    givenName = if ($item.FirstName) { [string]$item.FirstName } else { $null }
    middleName = if ($item.MiddleName) { [string]$item.MiddleName } else { $null }
    surname = if ($item.LastName) { [string]$item.LastName } else { $null }
    companyName = if ($item.CompanyName) { [string]$item.CompanyName } else { $null }
    department = if ($item.Department) { [string]$item.Department } else { $null }
    jobTitle = if ($item.JobTitle) { [string]$item.JobTitle } else { $null }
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

function Apply-PayloadToContact($item, $p) {
  if ($null -ne $p.title) { $item.Title = [string]$p.title }
  if ($null -ne $p.givenName) { $item.FirstName = [string]$p.givenName }
  if ($null -ne $p.middleName) { $item.MiddleName = [string]$p.middleName }
  if ($null -ne $p.surname) { $item.LastName = [string]$p.surname }
  if ($null -ne $p.displayName -and [string]$p.displayName -ne '') {
    try { $item.FileAs = [string]$p.displayName } catch {}
  }
  if ($null -ne $p.companyName) { $item.CompanyName = [string]$p.companyName }
  if ($null -ne $p.department) { $item.Department = [string]$p.department }
  if ($null -ne $p.jobTitle) { $item.JobTitle = [string]$p.jobTitle }
  if ($null -ne $p.businessHomePage) { $item.BusinessHomePage = [string]$p.businessHomePage }
  if ($null -ne $p.personalNotes) { $item.Body = [string]$p.personalNotes }
  if ($null -ne $p.mobilePhone) { $item.MobileTelephoneNumber = [string]$p.mobilePhone }

  if ($null -ne $p.emailAddresses) {
    $emArr = @($p.emailAddresses)
    if ($emArr.Count -ge 1 -and $emArr[0].address) { $item.Email1Address = [string]$emArr[0].address }
    if ($emArr.Count -ge 2 -and $emArr[1].address) { $item.Email2Address = [string]$emArr[1].address }
    if ($emArr.Count -ge 3 -and $emArr[2].address) { $item.Email3Address = [string]$emArr[2].address }
  }

  if ($null -ne $p.businessPhones) {
    $bpArr = @($p.businessPhones)
    if ($bpArr.Count -ge 1) { $item.BusinessTelephoneNumber = [string]$bpArr[0] }
    if ($bpArr.Count -ge 2) { $item.Business2TelephoneNumber = [string]$bpArr[1] }
  }

  if ($null -ne $p.homePhones) {
    $hpArr = @($p.homePhones)
    if ($hpArr.Count -ge 1) { $item.HomeTelephoneNumber = [string]$hpArr[0] }
    if ($hpArr.Count -ge 2) { $item.Home2TelephoneNumber = [string]$hpArr[1] }
  }

  if ($null -ne $p.businessAddress) {
    if ($null -ne $p.businessAddress.street) { $item.BusinessAddressStreet = [string]$p.businessAddress.street }
    if ($null -ne $p.businessAddress.city) { $item.BusinessAddressCity = [string]$p.businessAddress.city }
    if ($null -ne $p.businessAddress.state) { $item.BusinessAddressState = [string]$p.businessAddress.state }
    if ($null -ne $p.businessAddress.postalCode) { $item.BusinessAddressPostalCode = [string]$p.businessAddress.postalCode }
    if ($null -ne $p.businessAddress.countryOrRegion) { $item.BusinessAddressCountry = [string]$p.businessAddress.countryOrRegion }
  }

  if ($null -ne $p.homeAddress) {
    if ($null -ne $p.homeAddress.street) { $item.HomeAddressStreet = [string]$p.homeAddress.street }
    if ($null -ne $p.homeAddress.city) { $item.HomeAddressCity = [string]$p.homeAddress.city }
    if ($null -ne $p.homeAddress.state) { $item.HomeAddressState = [string]$p.homeAddress.state }
    if ($null -ne $p.homeAddress.postalCode) { $item.HomeAddressPostalCode = [string]$p.homeAddress.postalCode }
    if ($null -ne $p.homeAddress.countryOrRegion) { $item.HomeAddressCountry = [string]$p.homeAddress.countryOrRegion }
  }

  if ($null -ne $p.otherAddress) {
    if ($null -ne $p.otherAddress.street) { $item.OtherAddressStreet = [string]$p.otherAddress.street }
    if ($null -ne $p.otherAddress.city) { $item.OtherAddressCity = [string]$p.otherAddress.city }
    if ($null -ne $p.otherAddress.state) { $item.OtherAddressState = [string]$p.otherAddress.state }
    if ($null -ne $p.otherAddress.postalCode) { $item.OtherAddressPostalCode = [string]$p.otherAddress.postalCode }
    if ($null -ne $p.otherAddress.countryOrRegion) { $item.OtherAddressCountry = [string]$p.otherAddress.countryOrRegion }
  }

  if ($null -ne $p.birthday -and [string]$p.birthday -match '^\\d{4}-\\d{2}-\\d{2}$') {
    try {
      $item.Birthday = [datetime]::ParseExact([string]$p.birthday, 'yyyy-MM-dd', $null)
    } catch {}
  }

  if ($null -ne $p.categories) {
    $item.Categories = (@($p.categories) -join ', ')
  }
}

$rawInput = Get-Content -Path $InputPath -Raw -Encoding UTF8
$req = $rawInput | ConvertFrom-Json

$outlook = Get-OutlookApp
$ns = $outlook.GetNamespace("MAPI")
$defaultContacts = $ns.GetDefaultFolder(10)

switch ($req.action) {
  "connect" {
    $userName = "Lokales Outlook"
    $userEmail = ""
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

  "listFolders" {
    $folders = @(@{ id = "default"; displayName = "Kontakte (Standardordner)"; isDefault = $true })
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.DefaultItemType -eq 2) {
        $folders += @{ id = [string]$sub.EntryID; displayName = [string]$sub.Name; isDefault = $false }
      }
    }
    ConvertTo-Json -InputObject $folders -Depth 4 -Compress
  }

  "createFolder" {
    $targetName = [string]$req.displayName
    $existing = $null
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.Name -eq $targetName) { $existing = $sub; break }
    }
    if (-not $existing) {
      $existing = $defaultContacts.Folders.Add($targetName, 10)
    }
    $out = @{ id = [string]$existing.EntryID; displayName = [string]$existing.Name }
    $out | ConvertTo-Json -Depth 4 -Compress
  }

  "listContacts" {
    $result = New-Object System.Collections.ArrayList
    $targetFolders = @($defaultContacts)
    foreach ($sub in $defaultContacts.Folders) {
      if ($sub.DefaultItemType -eq 2) { $targetFolders += $sub }
    }
    foreach ($fld in $targetFolders) {
      foreach ($item in $fld.Items) {
        if ($result.Count -ge 1500) { break }
        if ($item.Class -eq 40) {
          [void]$result.Add((Convert-OutlookContactToObj $item))
        }
      }
      if ($result.Count -ge 1500) { break }
    }
    ConvertTo-Json -InputObject $result.ToArray() -Depth 8 -Compress
  }

  "sync" {
    $targetFolder = $defaultContacts
    if ($req.folderId -and [string]$req.folderId -ne "default") {
      try { $targetFolder = $ns.GetFolderFromID([string]$req.folderId) } catch { $targetFolder = $defaultContacts }
    }

    $results = @()
    $idx = 0
    foreach ($entry in $req.items) {
      try {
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

  "undo" {
    $deleted = 0
    $restored = 0
    $errors = @()
    foreach ($id in $req.deleteIds) {
      try {
        $item = $ns.GetItemFromID([string]$id)
        if ($item) { $item.Delete(); $deleted++ }
      } catch {
        $errors += $_.Exception.Message
      }
    }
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

async function runOutlookBridge<T>(payload: Record<string, unknown>): Promise<T> {
  assertWindows();
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ki-outlook-'));
  const scriptPath = path.join(tmpDir, 'bridge.ps1');
  const inputPath = path.join(tmpDir, 'input.json');

  try {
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
    if (!trimmed) {
      return [] as unknown as T;
    }
    return JSON.parse(trimmed) as T;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(`Lokales Outlook nicht erreichbar: ${msg}`);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

export async function connectLocalOutlook(): Promise<LocalOutlookConnectResult> {
  return await runOutlookBridge<LocalOutlookConnectResult>({ action: 'connect' });
}

export async function listLocalOutlookFolders(): Promise<OutlookFolder[]> {
  const raw = await runOutlookBridge<OutlookFolder | OutlookFolder[]>({ action: 'listFolders' });
  return Array.isArray(raw) ? raw : [raw];
}

export async function createLocalOutlookFolder(displayName: string): Promise<OutlookFolder> {
  return await runOutlookBridge<OutlookFolder>({ action: 'createFolder', displayName });
}

export async function listLocalOutlookContacts(): Promise<OutlookExistingContact[]> {
  const raw = await runOutlookBridge<OutlookExistingContact | OutlookExistingContact[]>({
    action: 'listContacts',
  });
  return Array.isArray(raw) ? raw : raw ? [raw] : [];
}

export async function syncLocalOutlookContacts(params: {
  folderId: string;
  items: LocalSyncRequestItem[];
}): Promise<LocalSyncResultItem[]> {
  if (params.items.length === 0) return [];
  const raw = await runOutlookBridge<LocalSyncResultItem | LocalSyncResultItem[]>({
    action: 'sync',
    folderId: params.folderId,
    items: params.items,
  });
  return Array.isArray(raw) ? raw : [raw];
}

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
