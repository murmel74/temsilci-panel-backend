[Setup]
AppName=Temsilci Görev Paneli
AppVersion=1.0.0
DefaultDirName={pf}\Temsilci Gorev Paneli
DefaultGroupName=Temsilci Görev Paneli
OutputDir=installer_output
OutputBaseFilename=Temsilci_Gorev_Paneli_Setup
Compression=lzma
SolidCompression=yes
SetupIconFile=app\assets\icon.ico

[Files]
Source: "dist\Temsilci_Gorev_Paneli.exe"; DestDir: "{app}"; Flags: ignoreversion

[Tasks]
Name: "desktopicon"; Description: "Masaüstüne kısayol oluştur"; GroupDescription: "Ek seçenekler:"

[Icons]
Name: "{group}\Temsilci Görev Paneli"; Filename: "{app}\Temsilci_Gorev_Paneli.exe"
Name: "{commondesktop}\Temsilci Görev Paneli"; Filename: "{app}\Temsilci_Gorev_Paneli.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Temsilci_Gorev_Paneli.exe"; Description: "Temsilci Görev Paneli'ni çalıştır"; Flags: nowait postinstall skipifsilent