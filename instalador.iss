[Setup]
AppName=Biblioteca
AppVersion=1.0
AppPublisher=Instituto Nacional Dr. Pedro Miguel Rivera Damas
DefaultDirName={autopf}\Biblioteca
DefaultGroupName=Biblioteca
OutputDir=C:\Users\Reynaldo\Music\biblioteca\installer
OutputBaseFilename=Instalador_Biblioteca
SetupIconFile=C:\Users\Reynaldo\Music\biblioteca\icono.ico
Compression=lzma
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: desktopicon; Description: "Acceso directo en escritorio"

[Files]
Source: "C:\Users\Reynaldo\Music\biblioteca\dist\Biblioteca.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "C:\Users\Reynaldo\Music\biblioteca\dist\logo.png"; DestDir: "{app}"; Flags: ignoreversion
Source: "C:\Users\Reynaldo\Music\biblioteca\dist\libro.png"; DestDir: "{app}"; Flags: ignoreversion
Source: "C:\Users\Reynaldo\Music\biblioteca\dist\icono.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Biblioteca"; Filename: "{app}\Biblioteca.exe"; IconFilename: "{app}\icono.ico"
Name: "{group}\Desinstalar Biblioteca"; Filename: "{uninstallexe}"
Name: "{commondesktop}\Biblioteca"; Filename: "{app}\Biblioteca.exe"; IconFilename: "{app}\icono.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\Biblioteca.exe"; Description: "Abrir Biblioteca"; Flags: nowait postinstall skipifsilent