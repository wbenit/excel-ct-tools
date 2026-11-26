[CmdletBinding()]
param (
    [string]$Version = "1.0.0",
    # 是否跳过混淆步骤（调试打包排查用）
    [switch]$SkipObfuscation = $false
)

$ErrorActionPreference = "Stop"

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " [Release] 鑫壬报价系统 (XingRenQuote) 混淆打包流水线" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$rootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$csprojPath = Join-Path $rootDir "ExcelAddInDemo.csproj"
$releaseDir = Join-Path $rootDir "bin\Release\net48"
$payloadDir = Join-Path $rootDir "dist\InstallerPayload"
$appPayloadDir = Join-Path $payloadDir "App"
$defaultsPayloadDir = Join-Path $payloadDir "Defaults"

# 1. 清理旧 Release 输出目录，避免旧版 ExcelAddInDemo* 产物残留
Write-Host "`n[Step 1/4] 清理旧 Release 输出并初始化打包目录..." -ForegroundColor Yellow
if (Test-Path $releaseDir) {
    cmd /c "rmdir /s /q `"$releaseDir`"" | Out-Null
}
if (Test-Path (Join-Path $rootDir "dist")) {
    cmd /c "rmdir /s /q `"$rootDir\dist`"" | Out-Null
}

# 2. Release 编译并自动在 ExcelDnaPack 前触发 Obfuscar 混淆（将混淆版 XingRenQuote.dll 压入 -packed.xll）
if ($SkipObfuscation) {
    Write-Host "`n[Step 2/4] 跳过混淆，直接编译并执行 ExcelDnaPack..." -ForegroundColor DarkYellow
    dotnet build $csprojPath -c Release --no-restore
} else {
    Write-Host "`n[Step 2/4] 编译 Release -> Obfuscar 混淆 -> ExcelDnaPack 压入单文件 XLL..." -ForegroundColor Yellow
    dotnet build $csprojPath -c Release -p:ObfuscateBeforePack=true --no-restore
}
if ($LASTEXITCODE -ne 0) { throw "Release 编译或 ExcelDnaPack 打包失败！" }

# 验证已生成打包后的 -packed.xll（ExcelDnaPack 默认输出到 bin\Release\net48\publish\）
$packed64 = Join-Path $releaseDir "publish\XingRenQuote64-packed.xll"
$packed32 = Join-Path $releaseDir "publish\XingRenQuote-packed.xll"
if (-not (Test-Path $packed64)) { throw "未找到混淆打包产物: $packed64" }
Write-Host " -> 已生成混淆单文件加载项：$packed64" -ForegroundColor Green

# 3. 组装安装包载荷目录 (dist\InstallerPayload)
Write-Host "`n[Step 3/4] 组装安装包载荷目录..." -ForegroundColor Yellow
New-Item -ItemType Directory -Path $appPayloadDir -Force | Out-Null
New-Item -ItemType Directory -Path $defaultsPayloadDir -Force | Out-Null

# 3.1 复制单文件 XLL（重命名为正式加载文件名）及对应配置
Copy-Item $packed64 (Join-Path $appPayloadDir "XingRenQuote64.xll") -Force
if (Test-Path $packed32) {
    Copy-Item $packed32 (Join-Path $appPayloadDir "XingRenQuote.xll") -Force
}

# 3.2 复制运行时配置文件与原生依赖库 (SQLite / WebView2 / Interop)
foreach ($fileName in @("appsettings.json", "System.Data.SQLite.dll", "Microsoft.Office.Interop.Excel.dll")) {
    $src = Join-Path $releaseDir $fileName
    if (Test-Path $src) { Copy-Item $src $appPayloadDir -Force }
}
foreach ($subDir in @("Resources", "runtimes", "x64", "x86")) {
    $srcSub = Join-Path $releaseDir $subDir
    if (Test-Path $srcSub) {
        $dstSub = Join-Path $appPayloadDir $subDir
        & robocopy $srcSub $dstSub /E /NFL /NDL /NJH /NJS /NC /NS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "复制目录 $subDir 失败 (robocopy exit=$LASTEXITCODE)" }
    }
}
$global:LASTEXITCODE = 0

# 3.3 收集共享默认模板 (供首次安装按需播种至 %APPDATA%\XingRen\Shared\SharedData)
$seedSources = @(
    "E:\BaiduNetdiskWorkspace\BaseData\报价设置\ebox_export_config.json",
    "E:\BaiduNetdiskWorkspace\BaseData\报价设置\special_keywords_config.json",
    "E:\BaiduNetdiskWorkspace\BaseData\报价设置\personal_components.db",
    "E:\BaiduNetdiskWorkspace\BaseData\报价设置\formula_fee_settings.json"
)
foreach ($seed in $seedSources) {
    if (Test-Path $seed) {
        Copy-Item $seed $defaultsPayloadDir -Force
    }
}
Write-Host " -> 载荷组装完成！" -ForegroundColor Green

# 4. 调用 Inno Setup 6 编译生成 .exe 安装包
Write-Host "`n[Step 4/4] 编译生成 XingRenQuote_Setup_v${Version}_x64.exe..." -ForegroundColor Yellow
$iscc = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe",
    "D:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

$issPath = Join-Path $rootDir "installer\XingRenQuoteSetup.iss"
if (-not $iscc) { throw "未检测到 Inno Setup 6 (ISCC.exe)！" }

& $iscc "/DMyAppVersion=$Version" $issPath
if ($LASTEXITCODE -ne 0) { throw "Inno Setup 编译安装包失败！" }

$outExe = Join-Path $rootDir "dist\XingRenQuote_Setup_v${Version}_x64.exe"
$sizeMb = [math]::Round(((Get-Item $outExe).Length / 1MB), 2)
Write-Host "`n[SUCCESS] 鑫壬报价安装包已生成：$outExe (${sizeMb} MB)" -ForegroundColor Green