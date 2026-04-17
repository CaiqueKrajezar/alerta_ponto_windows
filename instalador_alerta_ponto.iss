[Setup]
AppName=Alerta de Ponto
AppVersion=1.0
DefaultDirName={autopf}\Alerta de Ponto
DefaultGroupName=Alerta de Ponto
OutputDir=output
OutputBaseFilename=Instalador_Alerta_de_Ponto
Compression=lzma
SolidCompression=yes
SetupIconFile=logo.ico

[Files]
Source: "dist\AlertaDePonto.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "logo.png"; DestDir: "{app}"; Flags: ignoreversion
Source: "logo.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Alerta de Ponto"; Filename: "{app}\AlertaDePonto.exe"
Name: "{commondesktop}\Alerta de Ponto"; Filename: "{app}\AlertaDePonto.exe"
Name: "{userstartup}\Alerta de Ponto"; Filename: "{app}\AlertaDePonto.exe"

[Run]
Filename: "{app}\AlertaDePonto.exe"; Description: "Abrir Alerta de Ponto"; Flags: nowait postinstall skipifsilent