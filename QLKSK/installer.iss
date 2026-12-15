[Setup]
AppName=QLab Pro
AppVersion=3.0.0.0
DefaultDirName={autopf}\QLab Pro
DefaultGroupName=QLab Pro
OutputDir=..\dist
OutputBaseFilename=QLab Pro-Setup
SetupIconFile=app.ico
Compression=lzma2
SolidCompression=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "bin\Release\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\QLab Pro"; Filename: "{app}\QLabPro.exe"
Name: "{commondesktop}\QLab Pro"; Filename: "{app}\QLabPro.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\QLabPro.exe"; Description: "Chay QLab Pro ngay"; Flags: nowait postinstall skipifsilent
