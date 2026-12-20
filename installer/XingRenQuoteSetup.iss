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
  #define MyAppVersion "1.0.2"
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
; 启用最终用户许可协议页面（UTF-8 BOM 编码）
LicenseFile=EULA.txt

[Languages]
; 使用仓库受控的官方简体中文语言包（兼容 Inno Setup 6.5.0+）
Name: "chinesesimplified"; MessagesFile: "Languages\ChineseSimplified.isl"

[Files]
Source: "XRQuote.ico"; DestDir: "{app}"; Flags: ignoreversion
; 1. 安装核心 XLL 插件、前端 Resources、WebView2 runtimes 与 SQLite 原生库
Source: "{#PayloadDir}\App\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

; 2. 安装共享默认种子模板（供首次启动按需播种至共享目录，不覆盖用户修改）
Source: "{#PayloadDir}\Defaults\*"; DestDir: "{app}\data\defaults"; Flags: ignoreversion recursesubdirs createallsubdirs

; 3. 随包附带微软官方 WebView2 Evergreen Bootstrapper（仅释放到临时目录供安装期按需调用）
Source: "deps\MicrosoftEdgeWebView2Bootstrapper.exe"; DestDir: "{tmp}"; Flags: deleteafterinstall skipifsourcedoesntexist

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

// 检测并按需引导安装 Microsoft Edge WebView2 Runtime
procedure EnsureWebView2Runtime();
var
  installerPath: String;
  resultCode: Integer;
  errCode: Integer;
begin
  // 若已安装则直接返回
  if IsWebView2Installed() then
    Exit;

  // 提取随包附带的微软官方在线引导程序至临时目录
  try
    ExtractTemporaryFile('MicrosoftEdgeWebView2Bootstrapper.exe');
  except
    // 若安装包未附带引导程序，则在下面回退为提示用户自行下载
  end;

  installerPath := ExpandConstant('{tmp}\MicrosoftEdgeWebView2Bootstrapper.exe');
  if FileExists(installerPath) then
  begin
    // 向用户说明即将静默联网补装运行环境
    if MsgBox('检测到当前系统缺少 Microsoft Edge WebView2 Runtime（插件界面必需组件）。是否立即联网静默安装？', mbConfirmation, MB_YESNO) = IDYES then
    begin
      if Exec(installerPath, '/silent /install', '', SW_SHOW, ewWaitUntilTerminated, resultCode) and (resultCode = 0) then
      begin
        // 安装成功或复核通过后直接返回
        if IsWebView2Installed() then
          Exit;
      end;
      // 静默补装失败或取消时给出明确手动下载指引
      MsgBox('WebView2 Runtime 自动安装未完成，请手动访问微软官网下载安装后再启动 Excel 使用本插件。', mbInformation, MB_OK);
      ShellExec('open', 'https://developer.microsoft.com/zh-cn/microsoft-edge/webview2/', '', '', SW_SHOWNORMAL, ewNoWait, errCode);
    end;
  end
  else
  begin
    // 无内置引导器时直接打开官方下载页提示用户手动安装
    MsgBox('提示：当前系统未检测到 Microsoft Edge WebView2 Runtime。安装完成后请安装 WebView2 Runtime，否则插件界面无法正常显示。', mbInformation, MB_OK);
    ShellExec('open', 'https://developer.microsoft.com/zh-cn/microsoft-edge/webview2/', '', '', SW_SHOWNORMAL, ewNoWait, errCode);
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

  // 在向导初始化完成后再触发 WebView2 补装检查，确保临时文件可正常解压
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    // 按需静默补装 WebView2 Runtime 运行环境
    EnsureWebView2Runtime();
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