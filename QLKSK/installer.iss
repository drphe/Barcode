[Setup]
AppName=Cong cu KSK
AppVersion=2.0
DefaultDirName={autopf}\CongCuKSK
DefaultGroupName=CongCuKSK
OutputDir=..\dist
OutputBaseFilename=CongCuKSK-Setup
Compression=lzma2
SolidCompression=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "bin\Release\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Cong cu KSK"; Filename: "{app}\CongCuKSK.exe"
Name: "{commondesktop}\Cong cu KSK"; Filename: "{app}\CongCuKSK.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\CongCuKSK.exe"; Description: "Chay Cong cu KSK ngay"; Flags: nowait postinstall skipifsilent
