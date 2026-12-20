[CmdletBinding()]
param (
    # 默认发行版本号（同步写入 DLL/XLL 元数据与安装包文件名）
    [string]$Version = "1.0.2",
    # 是否跳过混淆步骤（调试打包排查用）
    [switch]$SkipObfuscation = $false,
    # 可选：PFX 代码签名证书路径（留空则跳过签名并打印警告）
    [string]$SignCertPath = "",
    # 可选：PFX 代码签名证书密码
    [string]$SignCertPassword = "",
    # 可选：系统证书存储区中的代码签名证书指纹
    [string]$SignThumbprint = "",
    # 可选：RFC3161 时间戳服务器地址
    [string]$TimestampUrl = "http://timestamp.digicert.com"
)

$ErrorActionPreference = "Stop"

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " [Release] XR成套报价 (XRQuote) 混淆打包流水线" -ForegroundColor Cyan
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

# 2. Release 编译并同步写入版本号元数据（自动在 ExcelDnaPack 前触发 Obfuscar 混淆）
# 组装四段程序集版本号，确保文件属性与遥测上报一致
$asmVersion = if ($Version -match '^\d+\.\d+\.\d+$') { "$Version.0" } else { $Version }
if ($SkipObfuscation) {
    Write-Host "`n[Step 2/4] 跳过混淆，直接编译并执行 ExcelDnaPack (v$Version)..." -ForegroundColor DarkYellow
    dotnet build $csprojPath -c Release -p:Version=$Version -p:AssemblyVersion=$asmVersion -p:FileVersion=$asmVersion --no-restore
} else {
    Write-Host "`n[Step 2/4] 编译 Release (v$Version) -> Obfuscar 混淆 -> ExcelDnaPack 压入单文件 XLL..." -ForegroundColor Yellow
    dotnet build $csprojPath -c Release -p:ObfuscateBeforePack=true -p:Version=$Version -p:AssemblyVersion=$asmVersion -p:FileVersion=$asmVersion --no-restore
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
if (`$excelMethods.Count -lt 13) { throw "Excel 导出方法数量不足（当前 `$(`$excelMethods.Count)，预期 >= 13），已阻断打包！" }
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
# 从 Mapping.txt 反向查找已被高强度混淆的 PluginAuthService 类名与成员名，在不降低混淆强度的前提下执行真实端到端序列化校验
`$authMapPath = Join-Path (Split-Path -Parent '$obfDllPath') 'Mapping.txt'
`$obfAuthTypeName = 'ExcelAddInDemo.Auth.PluginAuthService'
`$obfSnapMethodName = 'GetStatusSnapshot'
if (Test-Path `$authMapPath) {
    `$inAuthBlock = `$false
    foreach (`$ml in (Get-Content `$authMapPath -Encoding UTF8)) {
        if (`$ml -match '^\[XingRenQuote\]ExcelAddInDemo\.Auth\.PluginAuthService\s*->\s*\[XingRenQuote\](.+)$') {
            `$obfAuthTypeName = `$matches[1].Trim()
            `$inAuthBlock = `$true
            continue
        }
        if (`$inAuthBlock -and `$ml -match '^\[') { `$inAuthBlock = `$false }
        if (`$inAuthBlock -and `$ml -match '::GetStatusSnapshot\[0\]\(\s*\)\s*->\s*(\S+)') {
            `$obfSnapMethodName = `$matches[1].Trim()
        }
    }
}
`$authSvcType = `$asm.GetType(`$obfAuthTypeName)
if (`$null -eq `$authSvcType) { throw "未在混淆产物中定位到授权服务类型: `$obfAuthTypeName" }
`$authInst = `$authSvcType.GetProperty('Instance', [System.Reflection.BindingFlags]'Public,NonPublic,Static').GetValue(`$null)
`$snapObj = `$authSvcType.GetMethod(`$obfSnapMethodName, [System.Reflection.BindingFlags]'Public,NonPublic,Instance').Invoke(`$authInst, `$null)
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

    # 校验 WinForms .resources 宿主类型在混淆后依然完整存在
    `$checkedResx = 0
    foreach (`$res in `$origMod.Resources) {
        if (`$res.Name -like '*.resources' -and `$res.Name -notlike '*.g.resources') {
            `$resType = `$res.Name.Substring(0, `$res.Name.Length - '.resources'.Length)
            if (`$origCecilTypes | Where-Object { `$_.FullName -eq `$resType } | Select-Object -First 1) {
                if (-not `$obfTypeMembers.ContainsKey(`$resType)) {
                    throw "WinForms 资源宿主类型被混淆丢失: `$resType"
                }
                `$checkedResx++
            }
        }
    }
    Write-Host " -> WinForms .resources 完整性校验通过（核验 `$checkedResx 项）"

    # 校验 RibbonController 与其公共回调方法完整保留
    `$ribType = `$obfCecilTypes | Where-Object { `$_.FullName -eq 'ExcelAddInDemo.RibbonController' } | Select-Object -First 1
    if (`$null -eq `$ribType) { throw "缺失 ExcelAddInDemo.RibbonController 回调类！" }
    `$ribPubCount = @(`$ribType.Methods | Where-Object { `$_.IsPublic -and -not `$_.IsConstructor -and -not `$_.IsSpecialName }).Count
    if (`$ribPubCount -lt 20) { throw "RibbonController 公共回调方法数量异常（当前 `$ribPubCount，预期 >= 20）！" }
    Write-Host " -> RibbonController 回调完整性校验通过（公共回调方法 `$ribPubCount 个）"

    # 从 Mapping.txt 统计实际混淆覆盖率并执行方法重命名下限断言
    `$mapPath = Join-Path (Split-Path -Parent '$obfDllPath') 'Mapping.txt'
    `$renamedTypes = 0; `$renamedMethods = 0; `$renamedFields = 0
    if (Test-Path `$mapPath) {
        foreach (`$line in (Get-Content `$mapPath -Encoding UTF8)) {
            if (-not `$line.Contains(' -> ') -or -not `$line.Contains('[XingRenQuote]')) { continue }
            if (`$line -match '^\[[^\]]+\].+\s->\s') { `$renamedTypes++ }
            elseif (`$line -match '^\t\[[^\]]+\].+::.+\[') { `$renamedMethods++ }
            elseif (`$line -match '^\t\S') { `$renamedFields++ }
        }
    }
    Write-Host " -> 混淆覆盖率统计: 重命名类型=`$renamedTypes, 重命名方法=`$renamedMethods, 重命名字段=`$renamedFields"
    if (`$renamedMethods -lt 1500) { throw "实际重命名方法数 (`$renamedMethods) 低于下限 (1500)，自动扫描混淆未充分生效！" }
} finally {
    # 及时释放 Cecil 模块句柄，避免锁定 DLL 文件
    `$origMod.Dispose()
    `$obfMod.Dispose()
}
"@
    # 写入临时 .ps1 文件并用独立子进程 -File 执行（避免 -EncodedCommand 超出 Windows 命令行上限）
    $tmpVerifyPath = Join-Path $rootDir "obj\Release\verify_obf_gate.ps1"
    New-Item -ItemType Directory -Path (Split-Path -Parent $tmpVerifyPath) -Force | Out-Null
    [System.IO.File]::WriteAllText($tmpVerifyPath, $verifyScript, (New-Object System.Text.UTF8Encoding($true)))
    try {
        & powershell -NoProfile -ExecutionPolicy Bypass -File $tmpVerifyPath
        if ($LASTEXITCODE -ne 0) { throw "混淆产物反射自检门禁未通过，打包已中止！" }
    } finally {
        if (Test-Path $tmpVerifyPath) { Remove-Item $tmpVerifyPath -Force -ErrorAction SilentlyContinue }
    }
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

# 3.2 复制运行时配置文件、托管外部核心与原生依赖库 (SQLite / WebView2 / Interop / DwgDimCore)
foreach ($fileName in @("appsettings.json", "System.Data.SQLite.dll", "Microsoft.Office.Interop.Excel.dll", "DwgDimCore.dll")) {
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

# 直接从受控安装目录复制 EULA.txt 至载荷 Resources，确保与安装向导一致
$eulaSourcePath = Join-Path $rootDir "installer\EULA.txt"
if (-not (Test-Path $eulaSourcePath)) { throw "缺失最终用户许可协议文件: $eulaSourcePath" }
New-Item -ItemType Directory -Path (Join-Path $appPayloadDir "Resources") -Force | Out-Null
Copy-Item $eulaSourcePath (Join-Path $appPayloadDir "Resources\EULA.txt") -Force

# 3.3 从仓库受控目录 installer\defaults\ 收集默认种子模板（任一缺失即阻断打包，解除本机路径依赖）
$defaultsSourceDir = Join-Path $rootDir "installer\defaults"
$seedFileNames = @(
    "ebox_export_config.json",
    "special_keywords_config.json",
    "personal_components.db",
    "formula_fee_settings.json",
    "ComponentGroupRules.json",
    "ModelParserConfig.json",
    "quotation_rules.json",
    "cabinet_pipeline_rules.json",
    "distribution_name_sort.json",
    "smart_input_config.json",
    "online_price_config.json",
    "target_price_adjust_config.json",
    "smart_components.json",
    "cloud_schemes.json",
    "component_match_filter_config.json",
    "cross_sheet_find_prefs.json",
    "EnterpriseSettings.json"
)
foreach ($seedName in $seedFileNames) {
    $seedPath = Join-Path $defaultsSourceDir $seedName
    if (-not (Test-Path $seedPath)) {
        throw "缺失受控默认模板文件: $seedPath，已阻断打包！"
    }
    Copy-Item $seedPath $defaultsPayloadDir -Force
}

# 3.4 执行安装包载荷完整性、HTML 自动扫描与开发路径污染断言
$requiredAppFiles = @(
    "XingRenQuote64.xll",
    "appsettings.json",
    "System.Data.SQLite.dll",
    "DwgDimCore.dll",
    "x64\SQLite.Interop.dll",
    "x86\SQLite.Interop.dll",
    "Resources\EULA.txt",
    "Resources\CabinetTemplate.xlsx"
)
# 自动扫描源码 Resources\*.html 生成完整门禁清单，新增 HTML 自动纳入校验
$allHtmlFiles = @(Get-ChildItem -Path (Join-Path $rootDir "Resources") -Filter "*.html" -File | Select-Object -ExpandProperty Name | Sort-Object -Unique)
if ($allHtmlFiles.Count -lt 49) {
    throw "自动扫描前端 HTML 数量不足（当前 $($allHtmlFiles.Count)，预期 >= 49），已阻断打包！"
}
Write-Host " -> 自动扫描 Excel 前端 HTML 清单: 共 $($allHtmlFiles.Count) 个页面" -ForegroundColor Cyan
foreach ($hf in $allHtmlFiles) {
    $requiredAppFiles += "Resources\$hf"
}
foreach ($relPath in $requiredAppFiles) {
    $checkPath = Join-Path $appPayloadDir $relPath
    if (-not (Test-Path $checkPath)) {
        throw "载荷完整性门禁失败，缺失必需文件: $checkPath"
    }
}
# 校验发行版 appsettings.json 未混入本机开发绝对路径
$payloadAppSettings = Get-Content (Join-Path $appPayloadDir "appsettings.json") -Raw -Encoding UTF8
if ($payloadAppSettings -match 'BaiduNetdiskWorkspace|x项目文件|E:\\\\Ace') {
    throw "安全门禁失败：载荷 appsettings.json 中仍包含开发机绝对路径！"
}
# 全量校验 Defaults\ 下所有默认种子 JSON：语法合法性、开发机绝对路径污染与 base64 图片残留
foreach ($jsonSeed in (Get-ChildItem -Path $defaultsPayloadDir -Filter "*.json" -File)) {
    $seedRaw = Get-Content $jsonSeed.FullName -Raw -Encoding UTF8
    try {
        $null = $seedRaw | ConvertFrom-Json
    } catch {
        throw "配置门禁失败：载荷 Defaults\$($jsonSeed.Name) JSON 语法非法：$($_.Exception.Message)"
    }
    if ($seedRaw -match 'BaiduNetdiskWorkspace|BaiduSyncdisk|CAD_Lib|42212|x项目文件|E:\\\\Ace|C:\\\\Users') {
        throw "安全门禁失败：载荷 Defaults\$($jsonSeed.Name) 中仍包含开发机绝对路径！"
    }
    if ($seedRaw -match 'data:image/') {
        throw "隐私门禁失败：载荷 Defaults\$($jsonSeed.Name) 中包含嵌入的 base64 图片数据！"
    }
}
# 校验默认种子 ebox_export_config.json 未残留历史层名笔误
$payloadExportCfg = Get-Content (Join-Path $defaultsPayloadDir "ebox_export_config.json") -Raw -Encoding UTF8
if ($payloadExportCfg -match '6尺寸标标注层') {
    throw "配置门禁失败：载荷 Defaults\ebox_export_config.json 中残留层名笔误「6尺寸标标注层」！"
}
# 校验默认种子 EnterpriseSettings.json 已脱敏（清空企业隐私与 Logo 字段）
$payloadEnterpriseObj = Get-Content (Join-Path $defaultsPayloadDir "EnterpriseSettings.json") -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($privField in @('companyName', 'englishName', 'logoBase64', 'quoter', 'contactPerson', 'contactPhone', 'salesRegion', 'customDataDirectory')) {
    if ($payloadEnterpriseObj.PSObject.Properties.Name -contains $privField -and -not [string]::IsNullOrWhiteSpace([string]$payloadEnterpriseObj.$privField)) {
        throw "隐私门禁失败：载荷 Defaults\EnterpriseSettings.json 的字段 $privField 未清空！"
    }
}
Write-Host " -> 载荷组装、17 项种子配置清洗审计与完整性门禁通过！" -ForegroundColor Green

# 定义可选 Authenticode 数字签名辅助函数
function Invoke-OptionalCodeSign([string[]]$FilePaths) {
    # 未提供证书路径且未提供指纹时直接提示并跳过
    if ([string]::IsNullOrWhiteSpace($SignCertPath) -and [string]::IsNullOrWhiteSpace($SignThumbprint)) {
        Write-Host "`n[WARN] 当前构建未执行 Authenticode 数字签名（仅限内测使用，公开发售前必须传入 -SignCertPath 或 -SignThumbprint 签名）。" -ForegroundColor Yellow
        return
    }
    # 自动探测 Windows SDK 中的 signtool.exe
    $signTool = Get-ChildItem "C:\Program Files (x86)\Windows Kits\10\bin" -Filter "signtool.exe" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match '\\x64\\' } |
        Sort-Object FullName -Descending |
        Select-Object -First 1 -ExpandProperty FullName
    if (-not $signTool) { throw "未找到 signtool.exe，无法完成数字签名！" }

    # 逐个对二进制文件执行 SHA-256 签名与时间戳加签
    foreach ($fp in $FilePaths) {
        if (-not (Test-Path $fp)) { continue }
        $argsList = @("sign", "/fd", "SHA256", "/tr", $TimestampUrl, "/td", "SHA256")
        if (-not [string]::IsNullOrWhiteSpace($SignCertPath)) {
            $argsList += @("/f", $SignCertPath)
            if (-not [string]::IsNullOrWhiteSpace($SignCertPassword)) {
                $argsList += @("/p", $SignCertPassword)
            }
        } else {
            $argsList += @("/sha1", $SignThumbprint)
        }
        $argsList += $fp
        & $signTool @argsList
        if ($LASTEXITCODE -ne 0) { throw "数字签名失败: $fp" }
        Write-Host " -> 已完成数字签名: $fp" -ForegroundColor Green
    }
}

# 安装包打包前先对核心二进制载荷执行可选签名
Invoke-OptionalCodeSign @(
    (Join-Path $appPayloadDir "XingRenQuote64.xll"),
    (Join-Path $appPayloadDir "XingRenQuote.xll"),
    (Join-Path $appPayloadDir "DwgDimCore.dll")
)

# 4. 调用 Inno Setup 6 编译生成 .exe 安装包
Write-Host "`n[Step 4/4] 编译生成 XRQuote_Setup_v${Version}_x64.exe..." -ForegroundColor Yellow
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

$outExe = Join-Path $rootDir "dist\XRQuote_Setup_v${Version}_x64.exe"
# 对最终生成的安装包 EXE 执行可选数字签名
Invoke-OptionalCodeSign @($outExe)
$sizeMb = [math]::Round(((Get-Item $outExe).Length / 1MB), 2)
Write-Host "`n[SUCCESS] XR成套报价安装包已生成：$outExe (${sizeMb} MB)" -ForegroundColor Green