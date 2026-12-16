; ============================================================
;  DocxClean MD - instalator (Inno Setup 6 sau 7, gratuit:
;  https://jrsoftware.org/isdl.php)
;
;  Cel mai simplu: ruleaza ..\build.bat. Face exe-ul, apoi, daca
;  Inno Setup e instalat, compileaza si instalatorul cu versiunea
;  luata din docxclean\config.py.
;  Manual: ISCC.exe /DAppVer=1.2.0 installer.iss
;  Rezultat: ..\Output\Setup_DocxCleanMD_<versiune>.exe
; ============================================================

#ifndef AppVer
  #define AppVer "1.2.0"
#endif
#define AppName "DocxClean MD"
#define AppExe "DocxCleanMD.exe"

[Setup]
AppId={{8E4A6C5F-9B1D-4F2E-A3C7-2D5E8F1A9B60}}
AppName={#AppName}
AppVersion={#AppVer}
AppVerName={#AppName} {#AppVer}
AppPublisher=DocxClean MD
AppPublisherURL=https://github.com/dudnicalexandru215/DocxCleanMD
VersionInfoVersion={#AppVer}.0
VersionInfoDescription={#AppName} Setup
; Implicit pentru utilizatorul curent, fara drepturi de administrator:
; se instaleaza in %LOCALAPPDATA%\Programs, unde aplicatia isi poate scrie
; setarile langa exe. Dialogul permite si instalarea pentru toti utilizatorii.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
DefaultDirName={autopf}\DocxCleanMD
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
UninstallDisplayIcon={app}\{#AppExe}
OutputDir=..\Output
OutputBaseFilename=Setup_DocxCleanMD_{#AppVer}
; Windows 10 sau mai nou, 64-bit (exe-ul PyInstaller e x64)
MinVersion=10.0
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
; inchide aplicatia pornita inainte sa inlocuiasca exe-ul la actualizare
CloseApplications=yes
RestartApplications=no
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; meniul Explorer se schimba: Windows trebuie anuntat
ChangesAssociations=yes
#if FileExists("..\assets\icon.ico")
SetupIconFile=..\assets\icon.ico
WizardSmallImageFile=..\assets\img_small.png
#endif

[Languages]
; romana apare doar daca Romanian.isl e pus langa acest fisier:
; https://jrsoftware.org/files/istrans/ (traducere neoficiala, nu vine cu Inno Setup)
#if FileExists("Romanian.isl")
Name: "ro"; MessagesFile: "Romanian.isl"
#endif
Name: "en"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
DesktopIcon=Scurtatura pe desktop
ContextMenu=Comanda "Curata cu DocxClean MD" in meniul clic dreapta pe fisierele .docx
ExtraTasks=Optiuni suplimentare:
LaunchNow=Porneste DocxClean MD acum
CleanWith=Curata cu DocxClean MD

[Tasks]
Name: "desktopicon"; Description: "{cm:DesktopIcon}"; GroupDescription: "{cm:ExtraTasks}"
Name: "contextmenu"; Description: "{cm:ContextMenu}"; GroupDescription: "{cm:ExtraTasks}"

[Files]
Source: "..\dist\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
; HKA = HKCU la instalare pentru utilizatorul curent, HKLM pentru toti.
; SystemFileAssociations adauga comanda fara sa schimbe programul care
; deschide .docx (Word ramane implicit).
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\DocxCleanMD"; \
    ValueType: string; ValueName: ""; ValueData: "{cm:CleanWith}"; \
    Flags: uninsdeletekey; Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\DocxCleanMD"; \
    ValueType: string; ValueName: "Icon"; ValueData: """{app}\{#AppExe}"",0"; \
    Tasks: contextmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.docx\shell\DocxCleanMD\command"; \
    ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; \
    Tasks: contextmenu

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchNow}"; \
    Flags: nowait postinstall skipifsilent

[UninstallDelete]
; documentele utilizatorului nu se ating; se sterg doar setarile (pot contine
; numele de pe foaia de titlu) si jurnalul, langa exe sau in %APPDATA%
Type: files; Name: "{app}\docxclean_settings.json"
Type: files; Name: "{app}\docxclean.log*"
Type: files; Name: "{userappdata}\DocxCleanMD\docxclean_settings.json"
Type: files; Name: "{userappdata}\DocxCleanMD\docxclean.log*"
Type: dirifempty; Name: "{userappdata}\DocxCleanMD"
