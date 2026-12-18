;
; @file installer.nsh
; @description NSIS-Erweiterungsskript für den Windows-Installer (`Kontakt-Import-Setup-${version}.exe`).
;
; Architektur und Zusammenspiel:
; - Eingebunden durch `apps/desktop/electron-builder.json5` (`nsis.include: 'build/installer.nsh'`).
; - Nutzt die von `apps/desktop/scripts/generate-assets.mjs` erzeugten Bitmaps (`installerHeader.bmp`,
;   `installerSidebar.bmp`) sowie `icon.ico`.
; - Ergänzt den automatischen Update-Flow von `apps/desktop/electron/updater.ts` (`electron-updater`):
;   Bei stillen Auto-Updates (`/S`) schützt `${Silent}` vor dem ungewollten Wiederanlegen gelöschter Desktop-Icons.
;
; Aufgaben:
; - Erzwingt eine Per-User-Installation ohne Administrator-Rechte (keine UAC-Abfrage).
; - Ersetzt den klassischen Begrüßungsdialog durch eine einzige Ja/Nein-Abfrage zum Desktop-Button.
; - Startet die App direkt nach der Installation im normalen Benutzerkontext und räumt bei Deinstallation auf.
;

; UI-Makros, Dialogvariablen und Installations-Logik ausschließlich in die Installer-EXE (nicht in den Uninstaller) einbinden
!ifndef BUILD_UNINSTALLER
  !include "nsDialogs.nsh"
  !include "LogicLib.nsh"
  !include "WinMessages.nsh"

  ; Zustandsvariablen für die benutzerdefinierte Desktop-Button-Abfrageseite
  Var CreateDesktopButton
  Var DesktopDialog
  Var RadioDesktopYes
  Var RadioDesktopNo

  ;
  ; NSIS-Makro `customInit`: Initialisiert Installer-Variablen vor der Anzeige der ersten Seite.
  ; Setzt die Desktop-Button-Auswahl standardmäßig auf "1" (Ja).
  ;
  !macro customInit
    StrCpy $CreateDesktopButton "1"
  !macroend

  ;
  ; NSIS-Makro `customInstallMode`: Überschreibt die Installationsmodus-Auswahl von electron-builder.
  ; Erzwingt Installation nur für den aktuellen Benutzer (`%LOCALAPPDATA%`) ohne Admin-Rechte oder Modus-Dialog.
  ;
  !macro customInstallMode
    ; Erzwingt Installation nur für den aktuellen Nutzer ohne Admin-Abfrage oder Modus-Dialog
    StrCpy $isForceCurrentInstall "1"
  !macroend

  ;
  ; NSIS-Makro `customWelcomePage`: Ersetzt die Standard-Willkommensseite durch die eigene Dialogseite `DesktopButtonPage`.
  ;
  !macro customWelcomePage
    Page custom DesktopButtonPage DesktopButtonPageLeave
  !macroend

  ;
  ; NSIS-Makro `customFinishPage`: Bleibt absichtlich leer, um die Abschluss-Seite zu überspringen,
  ; sodass sich Kontakt-Import unmittelbar nach der Installation automatisch startet.
  ;
  !macro customFinishPage
    ; Überspringt die Abschluss-Seite, damit sich die App direkt automatisch öffnet
  !macroend

  ;
  ; NSIS-Funktion `DesktopButtonPage`: Rendert die einzige interaktive Dialogseite vor der Installation.
  ; Bietet zwei Radio-Buttons (Desktop-Verknüpfung erstellen vs. nicht erstellen) und benennt den Weiter-Button um.
  ;
  Function DesktopButtonPage
    !insertmacro MUI_HEADER_TEXT "Kontakt-Import installieren" "Einzige Abfrage vor der Installation"

    ; Primäre Schaltfläche im Installer-Fenster auf "Jetzt installieren" umbenennen
    GetDlgItem $0 $HWNDPARENT 1
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Jetzt installieren"

    nsDialogs::Create 1018
    Pop $DesktopDialog
    ; Seite abbrechen, falls das Dialog-Handle nicht erstellt werden konnte
    ${If} $DesktopDialog == error
      Abort
    ${EndIf}

    ${NSD_CreateLabel} 0 8u 100% 28u "Kontakt-Import wird ohne Terminal im Hintergrund installiert und startet anschließend automatisch."
    Pop $0

    ${NSD_CreateLabel} 0 46u 100% 14u "Soll ein Desktop-Button (Verknüpfung auf dem Desktop) erstellt werden?"
    Pop $0

    ${NSD_CreateRadioButton} 12u 66u 90% 14u "Ja — Desktop-Button erstellen"
    Pop $RadioDesktopYes
    ${NSD_Check} $RadioDesktopYes

    ${NSD_CreateRadioButton} 12u 84u 90% 14u "Nein — Kein Desktop-Symbol erstellen"
    Pop $RadioDesktopNo

    ; Vorherige "Nein"-Wahl beim Zurücknavigieren auf der Dialogseite korrekt wiederherstellen
    ${If} $CreateDesktopButton == "0"
      ${NSD_Uncheck} $RadioDesktopYes
      ${NSD_Check} $RadioDesktopNo
    ${EndIf}

    nsDialogs::Show
  FunctionEnd

  ;
  ; NSIS-Funktion `DesktopButtonPageLeave`: Speichert beim Verlassen der Dialogseite
  ; den aktuellen Zustand des "Ja"-Radio-Buttons in `$CreateDesktopButton`.
  ;
  Function DesktopButtonPageLeave
    ${NSD_GetState} $RadioDesktopYes $0
    ; Auswahl "1" (Ja) oder "0" (Nein) anhand des Check-Status sichern
    ${If} $0 == ${BST_CHECKED}
      StrCpy $CreateDesktopButton "1"
    ${Else}
      StrCpy $CreateDesktopButton "0"
    ${EndIf}
  FunctionEnd

  ;
  ; NSIS-Makro `customInstall`: Läuft am Ende des Dateikopiervorgangs.
  ; Schließt das Installer-Fenster automatisch, legt bei interaktiver Zustimmung den Desktop-Shortcut an
  ; und startet die App im Benutzerkontext.
  ;
  !macro customInstall
    SetAutoClose true
    ; Bei stillen Auto-Updates (/S durch electron-updater) keinen abgelehnten oder gelöschten Desktop-Button wieder anlegen
    ${IfNot} ${Silent}
      ; Desktop-Verknüpfung nur dann erzeugen, wenn der Nutzer zuvor ausdrücklich zugestimmt hat
      ${If} $CreateDesktopButton == "1"
        CreateShortCut "$DESKTOP\Kontakt-Import.lnk" "$INSTDIR\${APP_EXECUTABLE_FILENAME}"
      ${EndIf}
      HideWindow
      ${StdUtils.ExecShellAsUser} $0 "$launchLink" "open" ""
    ${EndIf}
  !macroend
!endif

;
; NSIS-Makro `customUnInstall`: Entfernt bei der Deinstallation der Anwendung eine
; eventuell angelegte Desktop-Verknüpfung im aktuellen Benutzerprofil.
;
!macro customUnInstall
  Delete "$DESKTOP\Kontakt-Import.lnk"
!macroend
