; ============================================================
;  DocxClean MD - Installer (Inno Setup)
;  Se ruleaza cu Inno Setup Compiler (gratuit):
;  https://jrsoftware.org/isdl.php
;
;  PASUL 1: adauga imaginea dorita ca assets\icon.png (in folderul parinte)
;  PASUL 2: ruleaza ..\build.bat  -> genereaza assets\icon.ico + ..\dist\DocxCleanMD.exe
;  PASUL 3: deschide acest fisier in Inno Setup si apasa "Compile"
;  Rezultat: ..\Output\Setup_DocxCleanMD.exe  (installer clasic Next-Next-Finish)
; ============================================================

[Setup]
AppId={{8E4A6C5F-9B1D-4F2E-A3C7-2D5E8F1A9B60}}
AppName=DocxClean MD
AppVersion=1.2
AppPublisher=DocxClean MD
; Informatiile de versiune ale fisierului Setup (vizibile in Explorer:
; Proprietati -> Detalii). Fara ele, Explorer arata "0.0.0.0".
VersionInfoVersion=1.2.0.0
VersionInfoCompany=DocxClean MD
VersionInfoDescription=DocxClean MD Setup
VersionInfoTextVersion=1.2
DefaultDirName={autopf}\DocxCleanMD
DefaultGroupName=DocxClean MD
OutputDir=..\Output
OutputBaseFilename=Setup_DocxCleanMD
; Windows 10 sau mai nou (64-bit); exe-ul PyInstaller este x64
MinVersion=10.0
; Inchide o instanta rulata a aplicatiei inainte de inlocuirea exe-ului
CloseApplications=yes
RestartApplications=no
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; Iconul custom (optional): folosit doar daca build.bat l-a generat deja
; din ..\assets\icon.png. Daca lipseste, installer-ul compileaza cu iconul implicit.
#define IconExists FileExists("..\assets\icon.ico")
#if IconExists
SetupIconFile=..\assets\icon.ico
WizardSmallImageFile=..\assets\img_small.png
#endif
; Installer pe 64-bit (exe-ul generat de PyInstaller e x64)
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequiredOverridesAllowed=dialog

; NOTA: Inno Setup 7 nu mai include traducerile separate (ex. Romanian.isl).
; Installer-ul va folosi limba implicita (engleza). Daca vrei installer in romana:
; 1) descarca Romanian.isl de la https://jrsoftware.org/files/istrans/Romanian/Romanian.isl
; 2) copiaza-l in folderul aici, langa installer.iss (in installer\)
; 3) decomenteaza liniile de mai jos:
; [Languages]
; Name: "ro"; MessagesFile: "Romanian.isl"

[Files]
Source: "..\dist\DocxCleanMD.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\DocxClean MD"; Filename: "{app}\DocxCleanMD.exe"
Name: "{group}\Dezinstaleaza DocxClean MD"; Filename: "{uninstallexe}"
Name: "{autodesktop}\DocxClean MD"; Filename: "{app}\DocxCleanMD.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Creeaza o scurtatura pe desktop"; \
    GroupDescription: "Scurtaturi:"

[Run]
Filename: "{app}\DocxCleanMD.exe"; Description: "Lanseaza DocxClean MD acum"; \
    Flags: nowait postinstall skipifsilent

[UninstallDelete]
; documentele curatate ale utilizatorului NU se sterg la dezinstalare;
; se sterge doar fisierul de setari creat de aplicatie langa exe
Type: files; Name: "{app}\docxclean_settings.json"
