[Setup]
AppName=Duraid
AppVersion=1.0.0
AppPublisher=Duraid
AppPublisherURL=https://ebana.abark.com.pk
AppSupportURL=https://ebana.abark.com.pk
AppUpdatesURL=https://ebana.abark.com.pk
DefaultDirName={autopf}\Duraid
DefaultGroupName=Duraid
AllowNoIcons=yes
LicenseFile=LICENSE
OutputDir=dist
OutputBaseFilename=DuraidSetup
; SetupIconFile=assets\duraid.ico  ; Uncomment if you have an icon file
Compression=lzma
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
DisableProgramGroupPage=yes
DisableReadyPage=yes
DisableFinishedPage=no
DisableWelcomePage=no
ShowLanguageDialog=no
WizardResizable=no
WizardSizePercent=120

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
english.WelcomeLabel2=This will install [name/ver] on your computer.%n%nDuraid - AI-powered Arabic writing assistant.%n%nPerfecting your words in Word, Slack, and Notepad.%n%nClick Next to continue, or Cancel to exit Setup.
english.FinishedLabel=Setup has finished installing [name] on your computer.%n%nDuraid is ready to help you write better Arabic!

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "startupicon"; Description: "Start Duraid when Windows starts"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; Main launcher executable
Source: "publish\Duraid\Duraid.exe"; DestDir: "{app}"; Flags: ignoreversion

; Resources folder
Source: "publish\Duraid\Resources\*"; DestDir: "{app}\Resources"; Flags: ignoreversion recursesubdirs createallsubdirs skipifsourcedoesntexist

; Services folder - all service executables and dependencies
Source: "publish\Duraid\Services\*"; DestDir: "{app}\Services"; Flags: ignoreversion recursesubdirs createallsubdirs

; Logo for shortcuts (copy from source if icon doesn't exist)
Source: "src\ServiceLauncher\Resources\logo.png"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
; Start menu icons
Name: "{group}\Duraid"; Filename: "{app}\Duraid.exe"
Name: "{group}\{cm:UninstallProgram,Duraid}"; Filename: "{uninstallexe}"

; Desktop icon (optional)
Name: "{autodesktop}\Duraid"; Filename: "{app}\Duraid.exe"; Tasks: desktopicon

; Startup icon (optional - runs at Windows startup)
Name: "{userstartup}\Duraid"; Filename: "{app}\Duraid.exe"; Tasks: startupicon

[Registry]
; Register ebanah:// URL protocol for deep linking (authentication callbacks)
Root: HKCU; Subkey: "Software\Classes\ebanah"; ValueType: string; ValueName: ""; ValueData: "URL:Ebanah Protocol"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\ebanah"; ValueType: string; ValueName: "URL Protocol"; ValueData: ""
Root: HKCU; Subkey: "Software\Classes\ebanah\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Duraid.exe,0"
Root: HKCU; Subkey: "Software\Classes\ebanah\shell"; ValueType: string; ValueName: ""; ValueData: ""
Root: HKCU; Subkey: "Software\Classes\ebanah\shell\open"; ValueType: string; ValueName: ""; ValueData: ""
Root: HKCU; Subkey: "Software\Classes\ebanah\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\Duraid.exe"" ""%1"""

[Run]
; Launch after installation
Filename: "{app}\Duraid.exe"; Description: "{cm:LaunchProgram,Duraid}"; Flags: nowait postinstall skipifsilent

[UninstallRun]
; Kill running processes before uninstall
Filename: "taskkill"; Parameters: "/f /im Duraid.exe"; Flags: runhidden; RunOnceId: "KillDuraid"
Filename: "taskkill"; Parameters: "/f /im Overlay.exe"; Flags: runhidden; RunOnceId: "KillOverlay"
Filename: "taskkill"; Parameters: "/f /im WordService.exe"; Flags: runhidden; RunOnceId: "KillWordService"
Filename: "taskkill"; Parameters: "/f /im SlackService.exe"; Flags: runhidden; RunOnceId: "KillSlackService"
Filename: "taskkill"; Parameters: "/f /im NotepadService.exe"; Flags: runhidden; RunOnceId: "KillNotepadService"

[UninstallDelete]
; Clean up any runtime-generated files
Type: filesandordirs; Name: "{app}\logs"
Type: filesandordirs; Name: "{app}\cache"

[Code]
// Ensure any running Duraid processes are closed before installation
function InitializeSetup(): Boolean;
var
  ResultCode: Integer;
begin
  // Try to close running instances gracefully
  Exec('taskkill', '/f /im Duraid.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill', '/f /im Overlay.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill', '/f /im WordService.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill', '/f /im SlackService.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec('taskkill', '/f /im NotepadService.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  
  // Small delay to ensure processes are terminated
  Sleep(500);
  
  Result := True;
end;

// Custom wizard styling (optional - can be enabled with background image)
procedure InitializeWizard();
begin
  // Set custom colors for the wizard
  WizardForm.Color := clWhite;
  
  // Style the welcome page
  WizardForm.WelcomeLabel1.Font.Size := 14;
  WizardForm.WelcomeLabel1.Font.Style := [fsBold];
  WizardForm.WelcomeLabel1.Font.Color := $00663399; // Purple color
  
  WizardForm.WelcomeLabel2.Font.Size := 10;
  
  // Style the finish page
  WizardForm.FinishedHeadingLabel.Font.Size := 14;
  WizardForm.FinishedHeadingLabel.Font.Style := [fsBold];
  WizardForm.FinishedHeadingLabel.Font.Color := $00663399;
  
  // Hide the bevel separator
  WizardForm.Bevel.Visible := False;
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  // Update button text based on page
  if CurPageID = wpWelcome then
  begin
    WizardForm.NextButton.Caption := 'Install';
  end
  else if CurPageID = wpFinished then
  begin
    WizardForm.NextButton.Caption := 'Finish';
  end;
end;
