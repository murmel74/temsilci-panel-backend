[Setup]
AppName=TemsilciPanel
AppVersion=1.0.0
AppPublisher=Ufuk Şekir
DefaultDirName={autopf}\TemsilciPanel
DefaultGroupName=TemsilciPanel
OutputDir=C:\Users\ufuksek\PycharmProjects\TemsilciPanel_STABIL\release
OutputBaseFilename=TemsilciPanel_Setup_v1.0.0
Compression=lzma
SolidCompression=yes
WizardStyle=modern
SetupIconFile=C:\Users\ufuksek\PycharmProjects\TemsilciPanel_STABIL\app\assets\icon.ico
UninstallDisplayIcon={app}\TemsilciPanel.exe

[Languages]
Name: "turkish"; MessagesFile: "compiler:Languages\Turkish.isl"

[Tasks]
Name: "desktopicon"; Description: "Masaüstü kısayolu oluştur"; GroupDescription: "Ek görevler:"; Flags: unchecked

[Files]
Source: "C:\Users\ufuksek\PycharmProjects\TemsilciPanel_STABIL\dist\TemsilciPanel.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\TemsilciPanel"; Filename: "{app}\TemsilciPanel.exe"
Name: "{autodesktop}\TemsilciPanel"; Filename: "{app}\TemsilciPanel.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\TemsilciPanel.exe"; Description: "TemsilciPanel'i başlat"; Flags: nowait postinstall skipifsilent