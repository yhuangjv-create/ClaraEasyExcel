; Inno Setup 6 script — builds ClaraEasyExcel-<version>-setup.exe
;
;   python packaging/build.py                (does this for you)
;   "…\Inno Setup 6\ISCC.exe" /DAppVersion=1.26.7 packaging\installer.iss
;
; Per-user by default: no UAC prompt, installed to %LOCALAPPDATA%\Programs.
; Choosing "for all users" in the dialog installs to Program Files with UAC.

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

#define AppName "ClaraEasyExcel"
#define AppExe "ClaraEasyExcel.exe"
#define AppSrc SourcePath + "..\dist\ClaraEasyExcel"
#define AppUrl "https://github.com/yhuangjv-create/ClaraEasyExcel"

[Setup]
; A fixed AppId keeps upgrades/reinstalls in one place in Apps & Features.
AppId={{6F1B2C9E-7A4D-4F2B-9C51-3E8D0A5B7C41}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppName}
AppPublisherURL={#AppUrl}
AppSupportURL={#AppUrl}/issues
AppUpdatesURL={#AppUrl}/releases
AppComments=Excel 公式与 VBA 助手 / Excel formula and VBA sidecar
VersionInfoVersion={#AppVersion}
VersionInfoCompany={#AppName}
VersionInfoDescription={#AppName} Setup
VersionInfoCopyright=Copyright (c) 2026 yhuangjv-create. All rights reserved.
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
DisableWelcomePage=no
AllowNoIcons=yes
LicenseFile={#SourcePath}..\LICENSE
OutputDir={#SourcePath}..\dist\installer
OutputBaseFilename={#AppName}-{#AppVersion}-setup
SetupIconFile={#SourcePath}..\mkr\assets\clara.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName} {#AppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
; "commandline" is what the in-app updater relies on: it passes /ALLUSERS when the
; app lives somewhere only an administrator can write (Program Files), so the
; silent upgrade lands in the very same folder instead of adding a second copy.
PrivilegesRequiredOverridesAllowed=commandline dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
; Windows 10 1809+ / Windows 11.
MinVersion=10.0.17763
CloseApplications=yes
RestartApplications=no
SetupLogging=yes

[Languages]
Name: "chinesesimplified"; MessagesFile: "{#SourcePath}ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
; The whole PyInstaller folder: ClaraEasyExcel.exe + _internal (Qt, Python, mkr).
Source: "{#AppSrc}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"
Name: "{group}\{cm:UninstallProgram,{#AppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
; Unchecked: the in-app updater reopens the new version by itself once setup is
; done, and two launches at the same time would fight over the Excel sidebar.
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent unchecked

[UninstallDelete]
; Portable config the app writes next to the EXE (window position, language).
Type: files; Name: "{app}\config.json"
Type: dirifempty; Name: "{app}"

[Code]
// Excel is the one hard requirement.  Warn, never block: the user may be
// installing Office right after this.
function ExcelInstalled(): Boolean;
begin
  Result := RegKeyExists(HKEY_CLASSES_ROOT, 'Excel.Application\CLSID');
end;

procedure InitializeWizard();
begin
  if not ExcelInstalled() then
    MsgBox('本机暂未检测到 Microsoft Excel。' + #13#10 +
           '软件可以正常安装，但运行需要 Excel 2010 或更高版本（Microsoft 365 亦可）。'
           + #13#10#13#10 +
           'Microsoft Excel was not detected. Setup can continue, but the app '
           + 'needs Excel 2010 or later (Microsoft 365 works too).',
           mbInformation, MB_OK);
end;
