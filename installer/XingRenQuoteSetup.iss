; ============================================================================
; XR成套报价 (XRQuote) Inno Setup 6 安装脚本
; 特性：
;   1. 安装前检测 EXCEL.EXE 运行锁、.NET Framework 4.8 与 WebView2 Runtime
;   2. 安装程序与混淆打包后的单文件 .xll 至 {app}，默认模板释放至 {app}\data\defaults
;   3. 自动检测 Office Excel 版本与位数并写入 HKCU\...\Excel\Options\OPEN* 自动加载
;   4. 卸载时清理 Excel OPEN* 自动加载项，保留 %APPDATA%\XingRen 用户共享数据
; ============================================================================

#define MyAppName "XR成套报价"
; 仅在命令行未传入 /DMyAppVersion 时使用默认版本号
#ifndef MyAppVersion
  #define MyAppVersion "1.0.0"
#endif
#define MyAppPublisher "XingRen Project Team"
#define MyAppURL "https://www.xingren.online"
#define PayloadDir "..\dist\InstallerPayload"

[Setup]
AppId={{8A2B3C4D-5E6F-47A8-9B0C-1D2E3F4A5B6C}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
DefaultDirName={autopf}\XingRen\XR成套报价
DefaultGroupName=XR成套报价
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=XRQuote_Setup_v{#MyAppVersion}_x64
Compression=lzma2/fast
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
WizardStyle=modern
SetupIconFile=XRQuote.ico
UninstallDisplayIcon={app}\XRQuote.ico

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "XRQuote.ico"; DestDir: "{app}"; Flags: ignoreversion
; 1. 安装核心 XLL 插件、前端 Resources、WebView2 runtimes 与 SQLite 原生库
Source: "{#PayloadDir}\App\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

; 2. 安装共享默认种子模板（供首次启动按需播种至共享目录，不覆盖用户修改）
Source: "{#PayloadDir}\Defaults\*"; DestDir: "{app}\data\defaults"; Flags: ignoreversion recursesubdirs createallsubdirs

[Code]
// 检测 .NET Framework 4.8 是否已安装 (Release >= 528040)
function IsDotNet48Installed(): Boolean;
var
  releaseVal: Cardinal;
begin
  Result := False;
  if RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', releaseVal) then
  begin
    if releaseVal >= 528040 then
      Result := True;
  end;
end;

// 检测 WebView2 Runtime 是否已安装
function IsWebView2Installed(): Boolean;
var
  ver: String;
begin
  Result := RegQueryStringValue(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', ver) and (ver <> '');
  if not Result then
    Result := RegQueryStringValue(HKCU, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', ver) and (ver <> '');
end;

// 检测 EXCEL.EXE 是否正在运行，提示用户关闭避免文件锁定
function IsExcelRunning(): Boolean;
var
  ResultCode: Integer;
begin
  Result := False;
  if Exec('cmd.exe', '/c tasklist /FI "IMAGENAME eq EXCEL.EXE" | find /I "EXCEL.EXE" >nul', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    Result := (ResultCode = 0);
  end;
end;

// 探测当前电脑 Office Excel 是否为 64 位（默认优先 64 位，仅明确检测到 32 位且无 64 位时回退 x86）
function IsOffice64Bit(Ver: String): Boolean;
var
  platformVal: String;
  pathVal: String;
begin
  Result := True;
  // 检查 Office 365 / ClickToRun Platform
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform', platformVal) then
  begin
    if CompareText(platformVal, 'x86') = 0 then
    begin
      Result := False;
      Exit;
    end;
    if CompareText(platformVal, 'x64') = 0 then
    begin
      Result := True;
      Exit;
    end;
  end;
  // 检查 MSI 安装注册表视图
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\' + Ver + '\Excel\InstallRoot', 'Path', pathVal) and (pathVal <> '') then
  begin
    Result := True;
    Exit;
  end;
  if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Office\' + Ver + '\Excel\InstallRoot', 'Path', pathVal) and (pathVal <> '') then
  begin
    Result := False;
    Exit;
  end;
end;

// 为指定 Excel 版本注册自动加载 OPEN* 键值
procedure RegisterExcelVersionAddin(Ver: String);
var
  optionsKey: String;
  excelKey: String;
  xllName: String;
  targetValue: String;
  idx: Integer;
  valName: String;
  existingVal: String;
  freeValName: String;
begin
  excelKey := 'Software\Microsoft\Office\' + Ver + '\Excel';
  optionsKey := excelKey + '\Options';

  // 若该版本 Excel 从未运行过且无注册表项，仅对 16.0（2016/2019/2021/365）兜底创建
  if (not RegKeyExists(HKCU, excelKey)) and (Ver <> '16.0') then
    Exit;

  if IsOffice64Bit(Ver) then
    xllName := 'XingRenQuote64.xll'
  else
    xllName := 'XingRenQuote.xll';

  targetValue := '/R "' + ExpandConstant('{app}\') + xllName + '"';
  freeValName := '';

  // 扫描 OPEN ~ OPEN30，若已存在本插件条目则原地覆盖，否则寻找首个空闲槽位
  for idx := 0 to 30 do
  begin
    if idx = 0 then
      valName := 'OPEN'
    else
      valName := 'OPEN' + IntToStr(idx);

    if RegQueryStringValue(HKCU, optionsKey, valName, existingVal) then
    begin
      if (Pos('XingRenQuote', existingVal) > 0) or (Pos('ExcelAddInDemo', existingVal) > 0) then
      begin
        RegWriteStringValue(HKCU, optionsKey, valName, targetValue);
        Exit;
      end;
    end
    else
    begin
      if freeValName = '' then
        freeValName := valName;
    end;
  end;

  if freeValName <> '' then
    RegWriteStringValue(HKCU, optionsKey, freeValName, targetValue);
end;

// 卸载时清理指定 Excel 版本下的 XingRenQuote OPEN* 注册表项
procedure UnregisterExcelVersionAddin(Ver: String);
var
  optionsKey: String;
  idx: Integer;
  valName: String;
  existingVal: String;
begin
  optionsKey := 'Software\Microsoft\Office\' + Ver + '\Excel\Options';
  if not RegKeyExists(HKCU, optionsKey) then
    Exit;

  for idx := 0 to 30 do
  begin
    if idx = 0 then
      valName := 'OPEN'
    else
      valName := 'OPEN' + IntToStr(idx);

    if RegQueryStringValue(HKCU, optionsKey, valName, existingVal) then
    begin
      if (Pos('XingRenQuote', existingVal) > 0) or (Pos('ExcelAddInDemo', existingVal) > 0) then
      begin
        RegDeleteValue(HKCU, optionsKey, valName);
      end;
    end;
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;

  if not IsDotNet48Installed() then
  begin
    MsgBox('未检测到 .NET Framework 4.8 运行环境，请先安装后再运行本安装程序。', mbError, MB_OK);
    Result := False;
    Exit;
  end;

  if IsExcelRunning() then
  begin
    if MsgBox('检测到 Microsoft Excel (EXCEL.EXE) 正在运行，可能会锁定加载项文件。请先保存工作簿并关闭 Excel 后点击“确定”继续，或点击“取消”退出安装。', mbConfirmation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;

  if not IsWebView2Installed() then
  begin
    MsgBox('提示：当前系统未检测到 Microsoft Edge WebView2 Runtime。安装完成后请安装 WebView2 Runtime，否则插件界面无法正常显示。', mbInformation, MB_OK);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    RegisterExcelVersionAddin('16.0');
    RegisterExcelVersionAddin('15.0');
    RegisterExcelVersionAddin('14.0');
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
  begin
    UnregisterExcelVersionAddin('16.0');
    UnregisterExcelVersionAddin('15.0');
    UnregisterExcelVersionAddin('14.0');
  end;
end;