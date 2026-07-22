; Tracking Pro - agent installer (Inno Setup script)
; Builds Setup-TrackingProAgent.exe that installs the agent and auto-starts it at logon.
;
; PREREQ: install Inno Setup (https://jrsoftware.org/isinfo.php), then compile with:
;     "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" agent_installer.iss
;   (or open this file in the Inno Setup IDE and press F9)
;
; Put the files to ship next to this .iss: agent.py and a preset agent_config.json
; (generate one with:  python make_agent.py --name "Employee Name")
; Copy that person's deploy\<Name>\agent_config.json next to this script before compiling,
; or edit the [Files] section to point at it.

#define AppName "Tracking Pro Agent"
#define AppVer  "1.0"

[Setup]
AppName={#AppName}
AppVersion={#AppVer}
DefaultDirName={commonpf}\TrackingPro\Agent
DisableProgramGroupPage=yes
OutputBaseFilename=Setup-TrackingProAgent
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64
Uninstallable=yes

[Files]
Source: "agent\agent.py";           DestDir: "{app}"; Flags: ignoreversion
Source: "agent\agent_config.json";  DestDir: "{app}"; Flags: ignoreversion onlyifdoesntexist

[Run]
; register a logon scheduled task that starts the agent hidden at every logon, and start it now
Filename: "schtasks.exe"; \
  Parameters: "/Create /F /SC ONLOGON /RL HIGHEST /TN ""TrackingProAgent"" /TR ""\""{code:GetPythonW}\"" \""{app}\agent.py\"""""; \
  Flags: runhidden
Filename: "schtasks.exe"; Parameters: "/Run /TN ""TrackingProAgent"""; Flags: runhidden

[UninstallRun]
Filename: "schtasks.exe"; Parameters: "/Delete /F /TN ""TrackingProAgent"""; Flags: runhidden

[Code]
{ find pythonw.exe so the task runs the agent without a console window }
function GetPythonW(Param: string): string;
var
  Names: TArrayOfString;
  I: Integer;
  Cand: string;
begin
  Result := 'pythonw.exe';
  SetArrayLength(Names, 4);
  Names[0] := ExpandConstant('{localappdata}\Programs\Python\Python313\pythonw.exe');
  Names[1] := ExpandConstant('{localappdata}\Programs\Python\Python312\pythonw.exe');
  Names[2] := 'C:\Python313\pythonw.exe';
  Names[3] := 'C:\Python312\pythonw.exe';
  for I := 0 to GetArrayLength(Names) - 1 do
    if FileExists(Names[I]) then begin Result := Names[I]; Exit; end;
end;
