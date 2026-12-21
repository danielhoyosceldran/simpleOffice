; Instalador único de simpleOffice: el usuario elige qué apps instalar.
; Se compila con build.ps1, que publica las apps, separa los archivos comunes y llama a ISCC.exe.
;
; Todas las apps van a la misma carpeta y comparten el runtime (artifacts\stage\common).
; Cada app aporta solo sus propios archivos (artifacts\stage\<app>).

#ifndef AppVersion
  #define AppVersion "0.1.0"
#endif
#ifndef StageDir
  #define StageDir "..\artifacts\stage"
#endif

#define Suite "simpleOffice"
#define SheetExe "simpleSheet.exe"
#define DocsExe "simpleDocs.exe"

[Setup]
AppId={{95BDFDBA-B502-446F-89B9-F935190AD408}
AppName={#Suite}
AppVersion={#AppVersion}
AppVerName={#Suite} {#AppVersion}
AppPublisher={#Suite}
DefaultDirName={autopf}\{#Suite}
DefaultGroupName={#Suite}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.19041
OutputDir=..\artifacts\installer
OutputBaseFilename=simpleOffice-{#AppVersion}-setup-x64
SetupIconFile=..\src\SimpleDocs.App\Assets\simpleDocs.ico
UninstallDisplayIcon={app}\{#DocsExe}
UninstallDisplayName={#Suite}
Compression=lzma2/ultra64
SolidCompression=yes
ShowLanguageDialog=auto
WizardStyle=modern
ChangesAssociations=yes
CloseApplications=yes

[Languages]
; Inglés primero: es el idioma de reserva si Windows está en otro idioma.
; Cada idioma lleva los textos del asistente de Inno Setup y los propios de i18n\<idioma>.isl.
Name: "en"; MessagesFile: "compiler:Default.isl,i18n\en.isl"
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl,i18n\es.isl"
Name: "ca"; MessagesFile: "compiler:Languages\Catalan.isl,i18n\ca.isl"
Name: "it"; MessagesFile: "compiler:Languages\Italian.isl,i18n\it.isl"
Name: "fr"; MessagesFile: "compiler:Languages\French.isl,i18n\fr.isl"

[Types]
Name: "full"; Description: "{cm:TypeFull}"
Name: "custom"; Description: "{cm:TypeCustom}"; Flags: iscustom

[Components]
Name: "sheet"; Description: "{cm:CompSheet}"; Types: full
Name: "docs"; Description: "{cm:CompDocs}"; Types: full

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "assocsheet"; Description: "{cm:TaskAssocSheet}"; GroupDescription: "{cm:TaskFilesGroup}"; Components: sheet
Name: "assocdocs"; Description: "{cm:TaskAssocDocs}"; GroupDescription: "{cm:TaskFilesGroup}"; Components: docs

[Files]
Source: "{#StageDir}\common\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#StageDir}\simpleSheet\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Components: sheet
Source: "{#StageDir}\simpleDocs\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Components: docs

[InstallDelete]
; Al quitar una app en una reinstalación («Elegir apps»), se borran sus archivos propios.
Type: files; Name: "{app}\{#SheetExe}"; Components: not sheet
Type: files; Name: "{app}\simpleSheet.*"; Components: not sheet
Type: files; Name: "{app}\App.xbf"; Components: not sheet
Type: files; Name: "{app}\MainWindow.xbf"; Components: not sheet
Type: files; Name: "{app}\{#DocsExe}"; Components: not docs
Type: files; Name: "{app}\simpleDocs.*"; Components: not docs
Type: files; Name: "{app}\DocsApp.xbf"; Components: not docs
Type: files; Name: "{app}\DocsWindow.xbf"; Components: not docs

[Icons]
Name: "{autoprograms}\simpleSheet"; Filename: "{app}\{#SheetExe}"; Components: sheet
Name: "{autoprograms}\simpleDocs"; Filename: "{app}\{#DocsExe}"; Components: docs
Name: "{autodesktop}\simpleSheet"; Filename: "{app}\{#SheetExe}"; Tasks: desktopicon; Components: sheet
Name: "{autodesktop}\simpleDocs"; Filename: "{app}\{#DocsExe}"; Tasks: desktopicon; Components: docs

[Registry]
; ProgIDs propios. Windows no permite fijar la app predeterminada desde un instalador:
; el usuario la elige en «Abrir con».

; --- simpleSheet ---
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.csv"; ValueType: string; ValueData: "{cm:TypeCsv}"; Flags: uninsdeletekey; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.csv\DefaultIcon"; ValueType: string; ValueData: "{app}\{#SheetExe},0"; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.csv\shell\open\command"; ValueType: string; ValueData: """{app}\{#SheetExe}"" ""%1"""; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.xlsx"; ValueType: string; ValueData: "{cm:TypeXlsx}"; Flags: uninsdeletekey; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.xlsx\DefaultIcon"; ValueType: string; ValueData: "{app}\{#SheetExe},0"; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleSheet.xlsx\shell\open\command"; ValueType: string; ValueData: """{app}\{#SheetExe}"" ""%1"""; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\.csv\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleSheet.csv"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\.tsv\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleSheet.csv"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\.xlsx\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleSheet.xlsx"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\Applications\{#SheetExe}\SupportedTypes"; ValueType: string; ValueName: ".csv"; ValueData: ""; Flags: uninsdeletekey; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\Applications\{#SheetExe}\SupportedTypes"; ValueType: string; ValueName: ".tsv"; ValueData: ""; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\Applications\{#SheetExe}\SupportedTypes"; ValueType: string; ValueName: ".xlsx"; ValueData: ""; Tasks: assocsheet
Root: HKA; Subkey: "Software\Classes\Applications\{#SheetExe}\shell\open\command"; ValueType: string; ValueData: """{app}\{#SheetExe}"" ""%1"""; Tasks: assocsheet

; --- simpleDocs ---
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.docx"; ValueType: string; ValueData: "{cm:TypeDocx}"; Flags: uninsdeletekey; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.docx\DefaultIcon"; ValueType: string; ValueData: "{app}\{#DocsExe},0"; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.docx\shell\open\command"; ValueType: string; ValueData: """{app}\{#DocsExe}"" ""%1"""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.odt"; ValueType: string; ValueData: "{cm:TypeOdt}"; Flags: uninsdeletekey; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.odt\DefaultIcon"; ValueType: string; ValueData: "{app}\{#DocsExe},0"; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.odt\shell\open\command"; ValueType: string; ValueData: """{app}\{#DocsExe}"" ""%1"""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.doc"; ValueType: string; ValueData: "{cm:TypeDoc}"; Flags: uninsdeletekey; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.doc\DefaultIcon"; ValueType: string; ValueData: "{app}\{#DocsExe},0"; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.doc\shell\open\command"; ValueType: string; ValueData: """{app}\{#DocsExe}"" ""%1"""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.rtf"; ValueType: string; ValueData: "{cm:TypeRtf}"; Flags: uninsdeletekey; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.rtf\DefaultIcon"; ValueType: string; ValueData: "{app}\{#DocsExe},0"; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\simpleOffice.simpleDocs.rtf\shell\open\command"; ValueType: string; ValueData: """{app}\{#DocsExe}"" ""%1"""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\.docx\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleDocs.docx"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\.odt\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleDocs.odt"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\.doc\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleDocs.doc"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\.rtf\OpenWithProgids"; ValueType: string; ValueName: "simpleOffice.simpleDocs.rtf"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\SupportedTypes"; ValueType: string; ValueName: ".docx"; ValueData: ""; Flags: uninsdeletekey; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\SupportedTypes"; ValueType: string; ValueName: ".odt"; ValueData: ""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\SupportedTypes"; ValueType: string; ValueName: ".doc"; ValueData: ""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\SupportedTypes"; ValueType: string; ValueName: ".rtf"; ValueData: ""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\SupportedTypes"; ValueType: string; ValueName: ".txt"; ValueData: ""; Tasks: assocdocs
Root: HKA; Subkey: "Software\Classes\Applications\{#DocsExe}\shell\open\command"; ValueType: string; ValueData: """{app}\{#DocsExe}"" ""%1"""; Tasks: assocdocs

[Registry]
; Idioma de las apps: el del asistente, salvo que el usuario ya hubiera elegido uno (se conserva al reinstalar).
Root: HKCU; Subkey: "Software\simpleOffice"; ValueType: string; ValueName: "Language"; ValueData: "{language}"; Flags: createvalueifdoesntexist uninsdeletevalue uninsdeletekeyifempty

[Run]
Filename: "{app}\{#DocsExe}"; Description: "{cm:LaunchProgram,simpleDocs}"; Flags: nowait postinstall skipifsilent unchecked; Components: docs
Filename: "{app}\{#SheetExe}"; Description: "{cm:LaunchProgram,simpleSheet}"; Flags: nowait postinstall skipifsilent unchecked; Components: sheet
