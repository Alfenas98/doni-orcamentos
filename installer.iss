[Setup]
AppName=Doni Radiadores - Gerador de Orcamentos
AppVersion=1.2
AppPublisher=Doni Radiadores LTDA-ME
DefaultDirName={autopf}\DoniOrcamentos
DefaultGroupName=Doni Radiadores
AllowNoIcons=yes
OutputDir=C:\Users\joaoa\Desktop\CLAUDE\installer_output
OutputBaseFilename=DoniOrcamentos_Setup_v1.2
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
DisableProgramGroupPage=yes
UninstallDisplayIcon={app}\DoniOrcamentos.exe
SetupIconFile=C:\Users\joaoa\Desktop\CLAUDE\doni_icon.ico
PrivilegesRequired=admin

[Languages]
Name: "portuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "Criar icone na Area de Trabalho"; GroupDescription: "Icones adicionais:"

[Files]
Source: "C:\Users\joaoa\Desktop\CLAUDE\dist\DoniOrcamentos\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Doni Orcamentos"; Filename: "{app}\DoniOrcamentos.exe"
Name: "{group}\Desinstalar Doni Orcamentos"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Doni Orcamentos"; Filename: "{app}\DoniOrcamentos.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\DoniOrcamentos.exe"; Description: "Abrir Doni Orcamentos agora"; Flags: nowait postinstall skipifsilent
