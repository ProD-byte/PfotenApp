; Installer der Pfoten App (Inno Setup 6)
; Bauen:  am einfachsten mit veroeffentlichen.ps1 (setzt die Version), sonst
;         "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" /DAppVersion=1.1.0 installer\PfotenApp.iss
; Voraussetzung: vorher die App mit PyInstaller nach dist\PfotenApp bauen.

#define AppName "Pfoten App"
#ifndef AppVersion
  #define AppVersion "1.1.0"
#endif
#define AppExe "PfotenApp.exe"

[Setup]
AppId={{74B53945-1AD9-4B59-8F90-8833BD0501BD}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=Pfoten App
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
; ohne Administratorrechte installierbar (für den aktuellen Benutzer),
; auf Wunsch auch für alle Benutzer
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=Ausgabe
OutputBaseFilename=PfotenApp-Setup-{#AppVersion}
SetupIconFile=..\pfoten.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
Compression=lzma2/max
SolidCompression=yes
LZMAUseSeparateProcess=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes
ChangesAssociations=yes

[Languages]
Name: "de"; MessagesFile: "compiler:Languages\German.isl"

[Tasks]
Name: "desktopicon"; Description: "Verknüpfung auf dem Desktop anlegen"; GroupDescription: "Zusätzliche Verknüpfungen:"
Name: "pfotendatei"; Description: ".pfoten-Dateien mit der Pfoten App öffnen"; GroupDescription: "Dateizuordnung:"

[Files]
Source: "..\dist\PfotenApp\*"; DestDir: "{app}"; Excludes: "daten\*,_temp\*,portable.txt"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{group}\{#AppName} deinstallieren"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Registry]
Root: HKA; Subkey: "Software\Classes\.pfoten"; ValueType: string; ValueName: ""; ValueData: "PfotenApp.Datei"; Flags: uninsdeletevalue; Tasks: pfotendatei
Root: HKA; Subkey: "Software\Classes\PfotenApp.Datei"; ValueType: string; ValueName: ""; ValueData: "Pfoten App – Hunde-Datei"; Flags: uninsdeletekey; Tasks: pfotendatei
Root: HKA; Subkey: "Software\Classes\PfotenApp.Datei\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#AppExe},0"; Tasks: pfotendatei
Root: HKA; Subkey: "Software\Classes\PfotenApp.Datei\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#AppExe}"" ""%1"""; Tasks: pfotendatei

[Run]
Filename: "{app}\{#AppExe}"; Description: "Pfoten App jetzt starten"; Flags: nowait postinstall skipifsilent
; nach einem automatischen (stillen) Update die App wieder starten
Filename: "{app}\{#AppExe}"; Flags: nowait postinstall; Check: WizardSilent

[Messages]
de.WelcomeLabel2=Dieser Assistent installiert [name/ver] auf Ihrem Computer.%n%nDie Pfoten App verwaltet und vermittelt Tierschutzhunde und bearbeitet Word-, PDF- und Excel-Dateien – ohne Microsoft Office und ohne Internet.%n%nIhre Daten werden im Ordner „Dokumente\Pfoten App“ gespeichert und bleiben bei einer Deinstallation erhalten.
