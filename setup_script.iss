; --- FRv.11 Installer Script ---

[Setup]
AppId={{FRv11-Unique-ID}}
AppName=FRv11 Filter Report
AppVersion=11.0
AppPublisher=Code-Programer
DefaultDirName={localappdata}\FRv11
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputBaseFilename=setup-FRv11
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "thai"; MessagesFile: "compiler:Languages\Thai.isl"

[Files]
Source: "dist\FRv11.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autodesktop}\FRv11 Filter Report"; Filename: "{app}\FRv11.exe"

[Run]
Filename: "{app}\FRv11.exe"; Description: "เปิดโปรแกรม FRv11"; Flags: nowait postinstall