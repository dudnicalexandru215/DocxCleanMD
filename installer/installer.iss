; ============================================================
;  DocxClean MD - instalator (Inno Setup 6 sau 7, gratuit:
;  https://jrsoftware.org/isdl.php)
;
;  Cel mai simplu: ruleaza ..\build.bat. Face exe-ul, apoi, daca
;  Inno Setup e instalat, compileaza si instalatorul cu versiunea
;  luata din docxclean\core\config.py.
;  Manual: ISCC.exe /DAppVer=2.0.0 installer.iss
;  Rezultat: ..\Output\Setup_DocxCleanMD_<versiune>.exe
; ============================================================

#ifndef AppVer
  #define AppVer "2.0.0"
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
ContextMenu=Submeniul "DocxClean MD" la clic dreapta pe .docx, .doc si .odt (Curata, Verifica, Foaie de titlu)
OpenWith=Programul apare in lista "Deschide cu" (Word ramane programul implicit)
Autostart=Porneste cu Windows, ascuns langa ceas (fereastra mini, folder urmarit)
ExtraTasks=Integrare cu Windows:
LaunchNow=Porneste DocxClean MD acum
MenuName=DocxClean MD
VerbClean=Curata
VerbCheck=Verifica greselile
VerbTitle=Adauga foaia de titlu
VerbOpen=Deschide in DocxClean MD
StyleTitle=Aspect
StyleDesc=Cum arata fereastra programului
StyleSub=Stilul se poate schimba oricand din Setari > Aspect. Functiile sunt aceleasi in toate.
StyleWin11=Windows 11 (recomandat)
StyleWin10=Windows 10
StyleWin7=Windows 7
StyleXP=Windows XP

[Tasks]
Name: "contextmenu"; Description: "{cm:ContextMenu}"; GroupDescription: "{cm:ExtraTasks}"
Name: "openwith"; Description: "{cm:OpenWith}"; GroupDescription: "{cm:ExtraTasks}"
Name: "autostart"; Description: "{cm:Autostart}"; GroupDescription: "{cm:ExtraTasks}"; Flags: unchecked
Name: "desktopicon"; Description: "{cm:DesktopIcon}"; GroupDescription: "{cm:ExtraTasks}"

[Files]
Source: "..\dist\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
; HKA = HKCU la instalare pentru utilizatorul curent, HKLM pentru toti.
; Aceleasi chei ca docxclean\integration.py, ca Setarile programului sa le vada.
; "Deschide cu": ProgID propriu si OpenWithProgids; Word ramane implicit.
Root: HKA; Subkey: "Software\Classes\DocxCleanMD.Document"; ValueType: string; ValueName: ""; \
    ValueData: "Document (DocxClean MD)"; Flags: uninsdeletekey; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\DocxCleanMD.Document\DefaultIcon"; ValueType: string; \
    ValueName: ""; ValueData: """{app}\{#AppExe}"",0"; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\DocxCleanMD.Document\shell\open\command"; ValueType: string; \
    ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.docx\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.doc\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.odt\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.rtf\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.txt\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
Root: HKA; Subkey: "Software\Classes\.md\OpenWithProgids"; ValueType: none; \
    ValueName: "DocxCleanMD.Document"; Flags: uninsdeletevalue; Tasks: openwith
; pornirea cu Windows: mereu in registrul utilizatorului curent
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; \
    ValueName: "DocxCleanMD"; ValueData: """{app}\{#AppExe}"" --tray"; \
    Flags: uninsdeletevalue; Tasks: autostart

[Code]
var
  StylePage: TInputOptionWizardPage;


{ pagina "Aspect" dupa alegerea folderului }
procedure InitializeWizard;
begin
  StylePage := CreateInputOptionPage(wpSelectDir, CustomMessage('StyleTitle'),
    CustomMessage('StyleDesc'), CustomMessage('StyleSub'), True, False);
  StylePage.Add(CustomMessage('StyleWin11'));
  StylePage.Add(CustomMessage('StyleWin10'));
  StylePage.Add(CustomMessage('StyleWin7'));
  StylePage.Add(CustomMessage('StyleXP'));
  StylePage.SelectedValueIndex := 0;
end;

function StyleKey: String;
begin
  case StylePage.SelectedValueIndex of
    1: Result := 'win10';
    2: Result := 'win7';
    3: Result := 'xp';
  else
    Result := 'win11';
  end;
end;

function BoolText(Value: Boolean): String;
begin
  if Value then Result := 'true' else Result := 'false';
end;

{ submeniul din Explorer: MUIVerb + SubCommands gol, verbele sub shell\ }
procedure AddVerb(Base, Name, Title, Arg: String);
var
  Cmd: String;
begin
  RegWriteStringValue(HKA, Base + '\shell\' + Name, 'MUIVerb', Title);
  if Arg = '' then
    Cmd := '"' + ExpandConstant('{app}\{#AppExe}') + '" "%1"'
  else
    Cmd := '"' + ExpandConstant('{app}\{#AppExe}') + '" ' + Arg + ' "%1"';
  RegWriteStringValue(HKA, Base + '\shell\' + Name + '\command', '', Cmd);
end;

function MenuExts: TArrayOfString;
begin
  SetArrayLength(Result, 3);
  Result[0] := '.docx';
  Result[1] := '.doc';
  Result[2] := '.odt';
end;

procedure WriteContextMenu;
var
  Exts: TArrayOfString;
  I: Integer;
  Base: String;
begin
  Exts := MenuExts;
  for I := 0 to GetArrayLength(Exts) - 1 do
  begin
    Base := 'Software\Classes\SystemFileAssociations\' + Exts[I] + '\shell\DocxCleanMD';
    RegWriteStringValue(HKA, Base, 'MUIVerb', CustomMessage('MenuName'));
    RegWriteStringValue(HKA, Base, 'SubCommands', '');
    RegWriteStringValue(HKA, Base, 'Icon', '"' + ExpandConstant('{app}\{#AppExe}') + '",0');
    AddVerb(Base, '1clean', CustomMessage('VerbClean'), '--clean');
    AddVerb(Base, '2check', CustomMessage('VerbCheck'), '--check');
    AddVerb(Base, '3title', CustomMessage('VerbTitle'), '--title');
    AddVerb(Base, '4open', CustomMessage('VerbOpen'), '');
  end;
end;

procedure DeleteContextMenu;
var
  Exts: TArrayOfString;
  I: Integer;
begin
  Exts := MenuExts;
  for I := 0 to GetArrayLength(Exts) - 1 do
    RegDeleteKeyIncludingSubkeys(HKA,
      'Software\Classes\SystemFileAssociations\' + Exts[I] + '\shell\DocxCleanMD');
end;

{ alegerile ajung la program: la prima pornire mesajul de bun venit pleaca de la ele }
procedure WriteChoices;
var
  Json: String;
begin
  Json := '{' + #13#10 +
    '  "style": "' + StyleKey + '",' + #13#10 +
    '  "context_menu": ' + BoolText(WizardIsTaskSelected('contextmenu')) + ',' + #13#10 +
    '  "open_with": ' + BoolText(WizardIsTaskSelected('openwith')) + ',' + #13#10 +
    '  "autostart": ' + BoolText(WizardIsTaskSelected('autostart')) + #13#10 +
    '}' + #13#10;
  SaveStringToFile(ExpandConstant('{app}\installer_choices.json'), Json, False);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    { versiunea veche avea o singura comanda pe .docx: se inlocuieste cu submeniul }
    DeleteContextMenu;
    if WizardIsTaskSelected('contextmenu') then
      WriteContextMenu;
    WriteChoices;
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usPostUninstall then
    DeleteContextMenu;
end;

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchNow}"; \
    Flags: nowait postinstall skipifsilent

[UninstallDelete]
; documentele utilizatorului nu se ating; se sterg doar setarile (pot contine
; numele de pe foaia de titlu) si jurnalul, langa exe sau in %APPDATA%
Type: files; Name: "{app}\docxclean_settings.json"
Type: files; Name: "{app}\docxclean_history.json"
Type: files; Name: "{app}\installer_choices.json"
Type: files; Name: "{app}\docxclean.log*"
Type: files; Name: "{userappdata}\DocxCleanMD\docxclean_settings.json"
Type: files; Name: "{userappdata}\DocxCleanMD\docxclean.log*"
Type: dirifempty; Name: "{userappdata}\DocxCleanMD"
