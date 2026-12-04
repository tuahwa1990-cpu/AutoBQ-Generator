; Pemasang Windows - dipasang untuk pengguna semasa (tidak perlu admin, kemaskini automatik berfungsi)
#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

[Setup]
AppId={{8E4C1C7A-5B1D-4E0B-9C55-2A7E6B1F3D90}
AppName=Auto BQ Generator
AppVersion={#AppVersion}
DefaultDirName={localappdata}\Programs\AutoBQ Generator
DefaultGroupName=Auto BQ Generator
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=dist
OutputBaseFilename=AutoBQ_Setup_{#AppVersion}
SetupIconFile=autobq.ico
UninstallDisplayIcon={app}\AutoBQ_Generator.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ChangesAssociations=yes
CloseApplications=yes

[Tasks]
Name: "desktopicon"; Description: "Cipta pintasan di Desktop"

[Files]
Source: "dist\AutoBQ_Generator.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Auto BQ Generator"; Filename: "{app}\AutoBQ_Generator.exe"
Name: "{userdesktop}\Auto BQ Generator"; Filename: "{app}\AutoBQ_Generator.exe"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Classes\.abq"; ValueType: string; ValueData: "AutoBQ.Project"; Flags: uninsdeletevalue
Root: HKCU; Subkey: "Software\Classes\AutoBQ.Project"; ValueType: string; ValueData: "Projek Auto BQ"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\AutoBQ.Project\DefaultIcon"; ValueType: string; ValueData: "{app}\AutoBQ_Generator.exe,0"
Root: HKCU; Subkey: "Software\Classes\AutoBQ.Project\shell\open\command"; ValueType: string; ValueData: """{app}\AutoBQ_Generator.exe"" ""%1"""

[Run]
Filename: "{app}\AutoBQ_Generator.exe"; Description: "Jalankan Auto BQ Generator"; Flags: nowait postinstall skipifsilent
