; Instalador de "Servidor de Pedidos" (Inno Setup 6)
; Se compila en GitHub Actions. No necesitas hacer nada a mano.
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
#define SpanishIsl CompilerPath + "Languages\Spanish.isl"

[Setup]
AppId={{B7E4A2D1-6C3F-4E58-9A10-7D2F5C8E1B34}
AppName=Servidor de Pedidos
AppVersion={#AppVersion}
AppPublisher=Toto Tools
DefaultDirName={autopf}\Servidor de Pedidos
DefaultGroupName=Servidor de Pedidos
DisableProgramGroupPage=yes
OutputDir=salida
OutputBaseFilename=Instalador-Servidor-de-Pedidos
SetupIconFile=servidor.ico
UninstallDisplayIcon={app}\servidor.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
#if FileExists(SpanishIsl)
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"
#else
Name: "en"; MessagesFile: "compiler:Default.isl"
#endif

[Tasks]
Name: "desktopicon"; Description: "Crear un icono en el escritorio"; GroupDescription: "Accesos directos:"
Name: "autostart"; Description: "Iniciar el servidor automaticamente al encender la PC"; GroupDescription: "Accesos directos:"; Flags: unchecked

[Dirs]
; Los datos (pedidos, stock, licencia, fotos) viven aqui y NO se borran al actualizar ni al desinstalar
Name: "{commonappdata}\ServidorPedidos"; Permissions: users-modify
Name: "{commonappdata}\ServidorPedidos\datos"; Permissions: users-modify

[Files]
Source: "..\servidor\servidor_pedidos.ps1"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\servidor\iniciar.bat"; DestDir: "{app}"; Flags: ignoreversion
Source: "modo-instalado.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "servidor.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\servidor\conector\*.dll"; DestDir: "{commonappdata}\ServidorPedidos\conector"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Servidor de Pedidos"; Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\servidor_pedidos.ps1"""; WorkingDir: "{app}"; IconFilename: "{app}\servidor.ico"
Name: "{autodesktop}\Servidor de Pedidos"; Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\servidor_pedidos.ps1"""; WorkingDir: "{app}"; IconFilename: "{app}\servidor.ico"; Tasks: desktopicon
Name: "{commonstartup}\Servidor de Pedidos"; Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\servidor_pedidos.ps1"""; WorkingDir: "{app}"; IconFilename: "{app}\servidor.ico"; Tasks: autostart

[Run]
; El conector de MariaDB (DLL) viene incluido en el instalador; no hace falta internet
; Permisos de red: asi el servidor corre sin pedir administrador y los telefonos pueden conectarse
Filename: "{sys}\netsh.exe"; Parameters: "http delete urlacl url=http://+:8081/"; Flags: runhidden; StatusMsg: "Configurando la red..."
Filename: "{sys}\netsh.exe"; Parameters: "http add urlacl url=http://+:8081/ sddl=D:(A;;GX;;;WD)"; Flags: runhidden
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""Servidor de Pedidos"""; Flags: runhidden
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""Servidor de Pedidos"" dir=in action=allow protocol=TCP localport=8081 profile=any"; Flags: runhidden
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\servidor_pedidos.ps1"""; WorkingDir: "{app}"; Description: "Abrir el Servidor de Pedidos ahora"; Flags: postinstall nowait skipifsilent

[UninstallRun]
Filename: "{sys}\netsh.exe"; Parameters: "http delete urlacl url=http://+:8081/"; Flags: runhidden; RunOnceId: "QuitarUrlAcl"
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""Servidor de Pedidos"""; Flags: runhidden; RunOnceId: "QuitarFirewall"
