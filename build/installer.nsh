; Formats the app reads but does not write (.xls, .xlsb, .ods and their templates): offered under
; "Open with", without taking them over. electron-builder's fileAssociations would make the app
; their default program.
!macro offerFileTypes
  Push $0
  StrCpy $0 "Software\Classes\Mythra Ledger.Import"
  WriteRegStr SHELL_CONTEXT "$0" "" "Spreadsheet"
  WriteRegStr SHELL_CONTEXT "$0\DefaultIcon" "" "$INSTDIR\${APP_EXECUTABLE_FILENAME},0"
  WriteRegStr SHELL_CONTEXT "$0\shell\open\command" "" '"$INSTDIR\${APP_EXECUTABLE_FILENAME}" "%1"'
  Pop $0
  !insertmacro offerFileType "xls"
  !insertmacro offerFileType "xlt"
  !insertmacro offerFileType "xlsb"
  !insertmacro offerFileType "ods"
  !insertmacro offerFileType "ots"
!macroend
!macro offerFileType EXT
  WriteRegNone SHELL_CONTEXT "Software\Classes\.${EXT}\OpenWithProgids" "Mythra Ledger.Import"
!macroend
!macro withdrawFileType EXT
  DeleteRegValue SHELL_CONTEXT "Software\Classes\.${EXT}\OpenWithProgids" "Mythra Ledger.Import"
!macroend

!macro customInstall
  !insertmacro offerFileTypes
!macroend

!macro customUnInstall
  !insertmacro withdrawFileType "xls"
  !insertmacro withdrawFileType "xlt"
  !insertmacro withdrawFileType "xlsb"
  !insertmacro withdrawFileType "ods"
  !insertmacro withdrawFileType "ots"
  DeleteRegKey SHELL_CONTEXT "Software\Classes\Mythra Ledger.Import"
!macroend
