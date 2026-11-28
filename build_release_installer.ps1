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

# 2.1 混淆产物反射自检门禁：独立子进程加载避免锁定 DLL，验证特性元数据零异常与导出宏名称完整保留
if (-not $SkipObfuscation) {
    Write-Host "`n[Step 2.1] 执行混淆产物反射自检门禁..." -ForegroundColor Yellow
    # 定位混淆输出 DLL、未混淆 DLL、依赖目录、ExcelDna.Integration 与 Mono.Cecil 目录
    $obfDllPath = Join-Path $releaseDir "Obfuscated\XingRenQuote.dll"
    $origDllPath = Join-Path $rootDir "obj\Release\net48\XingRenQuote.dll"
    $dnaLibDir = Join-Path $env:USERPROFILE ".nuget\packages\exceldna.integration\1.6.0\lib\net452"
    # 复用全局工具目录中的 Mono.Cecil.dll 进行 IL 静态审计（无需引入额外依赖）
    $cecilDllPath = Get-ChildItem -Path (Join-Path $env:USERPROFILE ".dotnet\tools\.store\obfuscar.globaltool") -Filter "Mono.Cecil.dll" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
    if (-not (Test-Path $obfDllPath)) { throw "未找到混淆输出程序集: $obfDllPath" }
    if (-not (Test-Path $origDllPath)) { throw "未找到未混淆程序集用于 DLR 对比: $origDllPath" }
    if (-not $cecilDllPath -or -not (Test-Path $cecilDllPath)) { throw "未找到 Mono.Cecil.dll，无法执行 DLR 动态绑定门禁！" }
    # 构造在独立 PowerShell 子进程中执行的反射检查脚本
    $verifyScript = @"
`$ErrorActionPreference = 'Stop'
# 记录正在解析的程序集名，防止 AssemblyResolve 嵌套触发 StackOverflowException
`$resolving = New-Object System.Collections.Generic.HashSet[string]
# 注册程序集解析事件以加载同级依赖与 ExcelDna.Integration
[AppDomain]::CurrentDomain.add_AssemblyResolve({
    param(`$s, `$e)
    `$simple = (New-Object System.Reflection.AssemblyName(`$e.Name)).Name
    # 跳过主程序集自身及多语言资源卫星程序集，避免递归解析或误加载未混淆版本
    if (`$simple -eq 'XingRenQuote' -or `$simple.EndsWith('.resources')) { return `$null }
    if (-not `$resolving.Add(`$simple)) { return `$null }
    try {
        foreach (`$d in @('$releaseDir', '$dnaLibDir')) {
            `$p = Join-Path `$d (`$simple + '.dll')
            if (Test-Path `$p) { return [System.Reflection.Assembly]::LoadFrom(`$p) }
        }
    } finally {
        `$resolving.Remove(`$simple) | Out-Null
    }
    return `$null
})
# 加载混淆后的主程序集
`$asm = [System.Reflection.Assembly]::LoadFrom('$obfDllPath')
`$caErrors = 0
`$excelMethods = New-Object System.Collections.Generic.List[string]
`$invalidNames = New-Object System.Collections.Generic.List[string]
# 遍历全部类型与方法，检测自定义特性解析及 ExcelCommand/ExcelFunction 导出完整性
foreach (`$t in `$asm.GetTypes()) {
    foreach (`$m in `$t.GetMethods([System.Reflection.BindingFlags]'Public,NonPublic,Static,Instance,DeclaredOnly')) {
        try {
            `$attrs = `$m.GetCustomAttributes(`$false)
            foreach (`$a in `$attrs) {
                `$attrName = `$a.GetType().FullName
                if (`$attrName -like '*ExcelDna*ExcelCommand*' -or `$attrName -like '*ExcelDna*ExcelFunction*') {
                    # 校验导出方法名是否为合法且可读的 ASCII 标识符（禁止空白或单字母混淆名）
                    if (`$m.Name -notmatch '^[A-Za-z_][A-Za-z0-9_]{2,}$') {
                        `$invalidNames.Add("`$(`$t.FullName).`$(`$m.Name)")
                    }
                    `$excelMethods.Add("`$(`$t.FullName).`$(`$m.Name)")
                }
            }
        } catch {
            # 统计特性元数据解析失败次数并打印前 10 条详情
            `$caErrors++
            if (`$caErrors -le 10) {
                Write-Host "[CA ERROR] `$(`$t.FullName).`$(`$m.Name): `$(`$_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}
Write-Host " -> 特性解析异常数 (CA ERROR): `$caErrors"
Write-Host " -> 检测到 Excel 导出方法数: `$(`$excelMethods.Count)"
# 打印全部导出方法名称供构建日志核查
foreach (`$em in `$excelMethods) { Write-Host "    * `$em" }
if (`$caErrors -gt 0) { throw "混淆产物存在 `$caErrors 处特性元数据解析异常，已阻断打包！" }
if (`$excelMethods.Count -lt 14) { throw "Excel 导出方法数量不足（当前 `$(`$excelMethods.Count)，预期 >= 14），已阻断打包！" }
if (`$invalidNames.Count -gt 0) { throw "存在被混淆或非法的 Excel 导出方法名：`$(`$invalidNames -join ', ')" }

# 校验 C# 匿名类型构造函数的参数名未被混淆擦除，防止 System.Text.Json 序列化崩溃
`$anonTypes = @(`$asm.GetTypes() | Where-Object { `$_.Name -like '*AnonymousType*' })
if (`$anonTypes.Count -lt 1) { throw "未检测到保留的匿名类型 (*AnonymousType*)，可能已被混淆重命名，已阻断打包！" }
`$nullParamAnons = New-Object System.Collections.Generic.List[string]
foreach (`$at in `$anonTypes) {
    foreach (`$ctor in `$at.GetConstructors()) {
        # 检查每个构造参数名称是否被置空
        foreach (`$p in `$ctor.GetParameters()) {
            if ([string]::IsNullOrEmpty(`$p.Name)) {
                `$nullParamAnons.Add(`$at.FullName)
                break
            }
        }
    }
}
if (`$nullParamAnons.Count -gt 0) { throw "存在构造参数名为 null 的匿名类型：`$(`$nullParamAnons[0]) 等共 `$(`$nullParamAnons.Count) 个" }
Write-Host " -> 匿名类型构造参数名校验通过（共 `$(`$anonTypes.Count) 个匿名类型，0 处参数名为 null）"

# 端到端校验混淆后的 PluginAuthService.GetStatusSnapshot() 可被 System.Text.Json 正常序列化
`$stjAsm = [System.Reflection.Assembly]::LoadFrom((Join-Path '$releaseDir' 'System.Text.Json.dll'))
`$jsType = `$stjAsm.GetType('System.Text.Json.JsonSerializer')
# 精确定位 Serialize(object, Type, JsonSerializerOptions) 重载
`$serMethod = `$jsType.GetMethods() | Where-Object {
    `$_.Name -eq 'Serialize' -and -not `$_.IsGenericMethod -and `$_.GetParameters().Count -eq 3 -and `$_.GetParameters()[0].ParameterType -eq [object]
} | Select-Object -First 1
# 反射获取授权服务单例并生成设备指纹快照
`$authSvcType = `$asm.GetType('ExcelAddInDemo.Auth.PluginAuthService')
`$authInst = `$authSvcType.GetProperty('Instance', [System.Reflection.BindingFlags]'Public,Static').GetValue(`$null)
`$snapObj = `$authSvcType.GetMethod('GetStatusSnapshot').Invoke(`$authInst, `$null)
# 使用 System.Text.Json 序列化快照并检查关键设备指纹字段
`$snapJson = [string]`$serMethod.Invoke(`$null, @(`$snapObj, `$snapObj.GetType(), `$null))
if ([string]::IsNullOrWhiteSpace(`$snapJson) -or `$snapJson -notmatch '"hwid"' -or `$snapJson -notmatch '"maskedHwid"' -or `$snapJson -notmatch '"deviceName"') {
    throw "GetStatusSnapshot() 序列化结果缺少硬件指纹字段：`$snapJson"
}
Write-Host " -> PluginAuthService.GetStatusSnapshot() JSON 序列化校验通过"

# 使用 Mono.Cecil 对全部 DLR dynamic 调用进行 IL 静态对比审计，确保零动态调用断裂
Add-Type -Path '$cecilDllPath'
`$origMod = [Mono.Cecil.ModuleDefinition]::ReadModule('$origDllPath')
`$obfMod = [Mono.Cecil.ModuleDefinition]::ReadModule('$obfDllPath')
try {
    # 递归展平模块内全部类型（含嵌套类）
    function Get-AllCecilTypes(`$types) {
        `$list = New-Object System.Collections.Generic.List[Mono.Cecil.TypeDefinition]
        foreach (`$item in `$types) {
            `$list.Add(`$item)
            if (`$item.HasNestedTypes) {
                foreach (`$nt in (Get-AllCecilTypes `$item.NestedTypes)) { `$list.Add(`$nt) }
            }
        }
        return `$list
    }
    `$origCecilTypes = Get-AllCecilTypes `$origMod.Types
    `$obfCecilTypes = Get-AllCecilTypes `$obfMod.Types
    # 使用强类型 Dictionary 存储成员映射，防止 Count/Keys 等成员名遮蔽 Hashtable 属性
    `$origMemberTypes = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[Mono.Cecil.TypeDefinition]]'
    foreach (`$ot in `$origCecilTypes) {
        if (`$ot.Name.StartsWith('<')) { continue }
        foreach (`$om in `$ot.Methods) {
            if (`$om.IsSpecialName) { continue }
            if (-not `$origMemberTypes.ContainsKey(`$om.Name)) {
                `$origMemberTypes[`$om.Name] = New-Object System.Collections.Generic.List[Mono.Cecil.TypeDefinition]
            }
            `$origMemberTypes[`$om.Name].Add(`$ot)
        }
    }
    # 汇总混淆产物中每个类型保留下来的方法与属性名集合
    `$obfTypeMembers = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.HashSet[string]]'
    foreach (`$bt in `$obfCecilTypes) {
        `$mSet = New-Object System.Collections.Generic.HashSet[string]
        foreach (`$bm in `$bt.Methods) { `$mSet.Add(`$bm.Name) | Out-Null }
        foreach (`$bp in `$bt.Properties) { `$mSet.Add(`$bp.Name) | Out-Null }
        `$obfTypeMembers[`$bt.FullName] = `$mSet
    }
    # 扫描未混淆 IL 中全部 Binder.InvokeMember 调用点并核对混淆产物是否仍保留对应成员名
    `$dlrBroken = New-Object System.Collections.Generic.HashSet[string]
    `$dlrAuditCount = 0
    foreach (`$ot in `$origCecilTypes) {
        foreach (`$om in `$ot.Methods) {
            if (-not `$om.HasBody) { continue }
            `$ins = `$om.Body.Instructions
            for (`$i = 0; `$i -lt `$ins.Count; `$i++) {
                `$op = `$ins[`$i]
                if (`$op.OpCode.Code -ne [Mono.Cecil.Cil.Code]::Call) { continue }
                `$mr = `$op.Operand -as [Mono.Cecil.MethodReference]
                if (`$null -eq `$mr -or `$mr.DeclaringType.FullName -ne 'Microsoft.CSharp.RuntimeBinder.Binder' -or `$mr.Name -ne 'InvokeMember') { continue }
                # 向前回溯提取被动态调用的方法名字符串（ldstr）
                `$memberName = `$null
                for (`$j = `$i - 1; `$j -ge [Math]::Max(0, `$i - 60); `$j--) {
                    if (`$ins[`$j].OpCode.Code -eq [Mono.Cecil.Cil.Code]::Ldstr) { `$memberName = [string]`$ins[`$j].Operand; break }
                }
                # 向后扫描提取静态方法动态调用的宿主类型（ldtoken）
                `$staticTargetType = `$null
                for (`$k = `$i + 1; `$k -lt [Math]::Min(`$ins.Count, `$i + 20); `$k++) {
                    if (`$ins[`$k].OpCode.Code -eq [Mono.Cecil.Cil.Code]::Ldtoken) {
                        `$tr = `$ins[`$k].Operand -as [Mono.Cecil.TypeReference]
                        if (`$tr) { `$staticTargetType = `$tr.FullName; break }
                    }
                }
                if ([string]::IsNullOrEmpty(`$memberName) -or -not `$origMemberTypes.ContainsKey(`$memberName)) { continue }
                # 计算调用方所属外部根类名，用于识别同类内部调用
                `$callerRoot = (`$ot.FullName -split '/')[0]
                foreach (`$declType in `$origMemberTypes[`$memberName]) {
                    `$declRoot = (`$declType.FullName -split '/')[0]
                    `$isMatch = (`$staticTargetType -eq `$declType.FullName) -or (`$callerRoot -eq `$declRoot)
                    if (-not `$isMatch) { continue }
                    `$dlrAuditCount++
                    `$kept = `$obfTypeMembers.ContainsKey(`$declType.FullName) -and `$obfTypeMembers[`$declType.FullName].Contains(`$memberName)
                    if (-not `$kept) {
                        `$dlrBroken.Add("`$(`$declType.FullName).`$memberName <-- `$(`$ot.FullName).`$(`$om.Name)") | Out-Null
                    }
                }
            }
        }
    }
    if (`$dlrBroken.Count -gt 0) {
        foreach (`$b in (`$dlrBroken | Sort-Object)) { Write-Host "[DLR BROKEN] `$b" -ForegroundColor Red }
        throw "检测到 `$(`$dlrBroken.Count) 处 DLR dynamic 方法调用被混淆破坏，已阻断打包！"
    }
    Write-Host " -> DLR dynamic 动态方法调用零断裂校验通过（共审计 `$dlrAuditCount 个动态调用点，0 处断裂）"
} finally {
    # 及时释放 Cecil 模块句柄，避免锁定 DLL 文件
    `$origMod.Dispose()
    `$obfMod.Dispose()
}
"@
    # 使用 UTF-16LE Base64 编码启动独立子进程执行校验，确保结束后完全释放文件锁
    $encodedVerify = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($verifyScript))
    & powershell -NoProfile -EncodedCommand $encodedVerify
    if ($LASTEXITCODE -ne 0) { throw "混淆产物反射自检门禁未通过，打包已中止！" }
    Write-Host " -> 反射自检门禁通过：特性零异常、导出宏完整、匿名类型序列化与 DLR 动态调用均正常。" -ForegroundColor Green
}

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