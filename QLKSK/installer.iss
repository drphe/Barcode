[Setup]
AppName=Quan Ly Kham Suc Khoe - Barcode
AppVersion=2.0
DefaultDirName={autopf}\QLKhamsuckhoe
DefaultGroupName=QLKhamsuckhoe
OutputDir=..\dist
OutputBaseFilename=QLKhamsuckhoe-Setup
Compression=lzma2
SolidCompression=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "bin\Release\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "XNKSK.mdb"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "Excel.mdb"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "DSKSKLoad.xls"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "Inbarcode.xls"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\QLKhamsuckhoe"; Filename: "{app}\QLKhamsuckhoe.exe"
Name: "{commondesktop}\QLKhamsuckhoe"; Filename: "{app}\QLKhamsuckhoe.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\QLKhamsuckhoe.exe"; Description: "Chay phan mem ngay"; Flags: nowait postinstall skipifsilent
