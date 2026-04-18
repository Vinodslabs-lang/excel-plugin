[Setup]
AppId={{6A74FB8D-A7E8-48A2-B9A3-40F9C7C0D9E3}
AppName=Bulk SMS Excel Add-in
AppVersion=1.0.0
DefaultDirName={userappdata}\BulkSmsExcel
DefaultGroupName=Bulk SMS Excel
DisableProgramGroupPage=yes
OutputDir=dist
OutputBaseFilename=BulkSmsExcelSetup
Compression=lzma
SolidCompression=yes
PrivilegesRequired=lowest

[Files]
Source: "..\dist\BulkSms.xlam"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\addin\manifest.xml"; DestDir: "{app}\addin"; Flags: ignoreversion
Source: "..\backend\*"; DestDir: "{app}\backend"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "Register-ExcelAddin.ps1"; DestDir: "{app}\installer"; Flags: ignoreversion

[Run]
Filename: "powershell.exe"; Parameters: "-ExecutionPolicy Bypass -File ""{app}\installer\Register-ExcelAddin.ps1"" -AddinSourcePath ""{app}\BulkSms.xlam"""; Flags: runhidden
