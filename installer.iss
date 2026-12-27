[Setup]
AppName=Менеджер переименования заявок
AppVersion=1.1
DefaultDirName={localappdata}\Programs\FestivalRenamer
DefaultGroupName=Менеджер переименования заявок
OutputDir=release
OutputBaseFilename=FestivalRenamer_Setup
Compression=lzma2/ultra64
SolidCompression=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"

[Tasks]
Name: "desktopicon"; Description: "Создать ярлык на рабочем столе"; GroupDescription: "Дополнительные задачи:"

[Files]
Source: "dist\FestivalRenamer\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Менеджер переименования заявок"; Filename: "{app}\FestivalRenamer.exe"
Name: "{autodesktop}\Менеджер переименования заявок"; Filename: "{app}\FestivalRenamer.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\FestivalRenamer.exe"; Description: "Запустить программу сейчас"; Flags: nowait postinstall skipifsilent
