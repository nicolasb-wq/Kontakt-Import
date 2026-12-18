!ifndef BUILD_UNINSTALLER
  !include "nsDialogs.nsh"
  !include "LogicLib.nsh"
  !include "WinMessages.nsh"

  Var CreateDesktopButton
  Var DesktopDialog
  Var RadioDesktopYes
  Var RadioDesktopNo

  !macro customInit
    StrCpy $CreateDesktopButton "1"
  !macroend

  !macro customInstallMode
    ; Erzwingt Installation nur für den aktuellen Nutzer ohne Admin-Abfrage oder Modus-Dialog
    StrCpy $isForceCurrentInstall "1"
  !macroend

  !macro customWelcomePage
    Page custom DesktopButtonPage DesktopButtonPageLeave
  !macroend

  !macro customFinishPage
    ; Überspringt die Abschluss-Seite, damit sich die App direkt automatisch öffnet
  !macroend

  Function DesktopButtonPage
    !insertmacro MUI_HEADER_TEXT "Kontakt-Import installieren" "Einzige Abfrage vor der Installation"

    ; Button-Beschriftung auf "Jetzt installieren" setzen
    GetDlgItem $0 $HWNDPARENT 1
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Jetzt installieren"

    nsDialogs::Create 1018
    Pop $DesktopDialog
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

    ${If} $CreateDesktopButton == "0"
      ${NSD_Uncheck} $RadioDesktopYes
      ${NSD_Check} $RadioDesktopNo
    ${EndIf}

    nsDialogs::Show
  FunctionEnd

  Function DesktopButtonPageLeave
    ${NSD_GetState} $RadioDesktopYes $0
    ${If} $0 == ${BST_CHECKED}
      StrCpy $CreateDesktopButton "1"
    ${Else}
      StrCpy $CreateDesktopButton "0"
    ${EndIf}
  FunctionEnd

  !macro customInstall
    ${If} $CreateDesktopButton == "1"
      CreateShortCut "$DESKTOP\Kontakt-Import.lnk" "$INSTDIR\${APP_EXECUTABLE_FILENAME}"
    ${EndIf}
    SetAutoClose true
    ${IfNot} ${Silent}
      HideWindow
      ${StdUtils.ExecShellAsUser} $0 "$launchLink" "open" ""
    ${EndIf}
  !macroend
!endif

!macro customUnInstall
  Delete "$DESKTOP\Kontakt-Import.lnk"
!macroend
