; Instalador "Vendedor de Pedidos" para la PC del vendedor (Inno Setup 6). Se compila en GitHub Actions.
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{3C9A7E21-5B4D-4F6A-8E12-A0B7D9C4F512}
AppName=Vendedor de Pedidos
AppVersion={#AppVersion}
AppPublisher=Toto Tools
DefaultDirName={localappdata}\Vendedor de Pedidos
DefaultGroupName=Vendedor de Pedidos
DisableProgramGroupPage=yes
OutputDir=salida
OutputBaseFilename=Instalador-Vendedor-de-Pedidos-PC
SetupIconFile=servidor.ico
UninstallDisplayIcon={app}\servidor.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear un icono en el escritorio"; GroupDescription: "Accesos directos:"

[Files]
Source: "vendedor\lanzar-vendedor.ps1"; DestDir: "{app}"; Flags: ignoreversion
Source: "servidor.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Vendedor de Pedidos"; Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File ""{app}\lanzar-vendedor.ps1"""; WorkingDir: "{app}"; IconFilename: "{app}\servidor.ico"
Name: "{autodesktop}\Vendedor de Pedidos"; Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File ""{app}\lanzar-vendedor.ps1"""; WorkingDir: "{app}"; IconFilename: "{app}\servidor.ico"; Tasks: desktopicon

[Run]
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File ""{app}\lanzar-vendedor.ps1"""; WorkingDir: "{app}"; Description: "Abrir Vendedor de Pedidos ahora"; Flags: postinstall nowait skipifsilent
