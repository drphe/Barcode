[Setup]
AppName=TubeCode
AppVersion=2.4.0.0
DefaultDirName={autopf}\TubeCode
DefaultGroupName=TubeCode
OutputDir=..\dist
OutputBaseFilename=TubeCode-Setup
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
Name: "{group}\TubeCode"; Filename: "{app}\TubeCode.exe"
Name: "{commondesktop}\TubeCode"; Filename: "{app}\TubeCode.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\TubeCode.exe"; Description: "Chay TubeCode ngay"; Flags: nowait postinstall skipifsilent
