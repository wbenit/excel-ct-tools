[CmdletBinding()]
param (
    # 输入未混淆 DLL 所在目录（含 XingRenQuote.dll 及依赖）
    [Parameter(Mandatory = $true)]
    [string]$InputDir,
    # 混淆输出目录
    [Parameter(Mandatory = $true)]
    [string]$OutputDir,
    # 可选：自定义 obfuscar.xml 模板路径
    [string]$TemplatePath = "",
    # 可选：生成的临时运行时配置路径
    [string]$RuntimeConfigPath = ""
)

$ErrorActionPreference = "Stop"

# 解析脚本与仓库根目录
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoDir = Split-Path -Parent $scriptDir
if ([string]::IsNullOrWhiteSpace($TemplatePath)) {
    $TemplatePath = Join-Path $repoDir "obfuscar.xml"
}
if ([string]::IsNullOrWhiteSpace($RuntimeConfigPath)) {
    $RuntimeConfigPath = Join-Path $repoDir "obj\Release\obfuscar.runtime.xml"
}

# 规范化输入与输出目录绝对路径
$inDirFull = [System.IO.Path]::GetFullPath($InputDir).TrimEnd('\')
$outDirFull = [System.IO.Path]::GetFullPath($OutputDir).TrimEnd('\')
$dllPath = Join-Path $inDirFull "XingRenQuote.dll"
if (-not (Test-Path $dllPath)) {
    throw "未找到待混淆主程序集: $dllPath"
}
if (-not (Test-Path $TemplatePath)) {
    throw "未找到 Obfuscar 配置模板: $TemplatePath"
}

# 确保输出与运行时配置目录存在
New-Item -ItemType Directory -Path $outDirFull -Force | Out-Null
New-Item -ItemType Directory -Path (Split-Path -Parent $RuntimeConfigPath) -Force | Out-Null

# 自动定位 Obfuscar 工具内置 Mono.Cecil.dll 与 ExcelDNA NuGet 工具目录
$cecilDllPath = Get-ChildItem -Path (Join-Path $env:USERPROFILE ".dotnet\tools\.store\obfuscar.globaltool") -Filter "Mono.Cecil.dll" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
if (-not $cecilDllPath -or -not (Test-Path $cecilDllPath)) {
    throw "未找到 Mono.Cecil.dll，请确认已安装 Obfuscar.GlobalTool！"
}
$nugetExcelDnaDir = Join-Path $env:USERPROFILE ".nuget\packages\exceldna.addin\1.6.0\tools\net452"
if (-not (Test-Path $nugetExcelDnaDir)) { $nugetExcelDnaDir = $inDirFull }

# 加载 Mono.Cecil 并扫描 XingRenQuote.dll 全部 IL 与资源特征
Add-Type -Path $cecilDllPath
$mod = [Mono.Cecil.ModuleDefinition]::ReadModule($dllPath)
try {
    # 递归展平模块内全部类型（含嵌套类）
    function Get-FlatTypes($typeCollection) {
        $result = New-Object System.Collections.Generic.List[Mono.Cecil.TypeDefinition]
        foreach ($item in $typeCollection) {
            $result.Add($item)
            if ($item.HasNestedTypes) {
                foreach ($nt in (Get-FlatTypes $item.NestedTypes)) { $result.Add($nt) }
            }
        }
        return $result
    }

    $allTypes = Get-FlatTypes $mod.Types
    # 建立 FullName -> TypeDefinition 索引表
    $typeMap = New-Object 'System.Collections.Generic.Dictionary[string, Mono.Cecil.TypeDefinition]'
    foreach ($t in $allTypes) {
        if (-not $typeMap.ContainsKey($t.FullName)) { $typeMap[$t.FullName] = $t }
    }

    # 按类型聚合需要保留的豁免标记（name / methods / properties / fields / events）
    $typeFlags = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.HashSet[string]]'
    # 精准方法级保护列表（键：Type.FullName|MethodName）
    $skipMethods = New-Object 'System.Collections.Generic.HashSet[string]'
    # 统计各项自动识别数供日志审计
    $statEntry = 0
    $statCmd = 0
    $statResx = 0
    $statEnum = 0
    $script:statDtoCount = 0
    $statDlr = 0

    # 辅助：登记某类型需要保留的维度
    function Add-TypeProtect([string]$typeFullName, [string[]]$flags) {
        if ([string]::IsNullOrWhiteSpace($typeFullName) -or $typeFullName.StartsWith('<')) { return }
        if (-not $typeFlags.ContainsKey($typeFullName)) {
            $typeFlags[$typeFullName] = New-Object System.Collections.Generic.HashSet[string]
        }
        foreach ($fl in $flags) { $typeFlags[$typeFullName].Add($fl) | Out-Null }
    }

    # 辅助：检测类型是否实现指定接口或继承指定基类（含同模块基类链）
    function Test-InheritsOrImplements($td, [string[]]$targetNames) {
        $cur = $td
        while ($null -ne $cur) {
            if ($cur.HasInterfaces) {
                foreach ($iface in $cur.Interfaces) {
                    if ($targetNames -contains $iface.InterfaceType.Name -or $targetNames -contains $iface.InterfaceType.FullName) {
                        return $true
                    }
                }
            }
            if ($null -ne $cur.BaseType) {
                if ($targetNames -contains $cur.BaseType.Name -or $targetNames -contains $cur.BaseType.FullName) {
                    return $true
                }
                if ($typeMap.ContainsKey($cur.BaseType.FullName)) {
                    $cur = $typeMap[$cur.BaseType.FullName]
                    continue
                }
            }
            break
        }
        return $false
    }

    # 辅助：递归展开 TypeReference 将引用到的本模块 DTO 属性/字段纳入保护
    $visitedDto = New-Object System.Collections.Generic.HashSet[string]
    function Add-DtoTypeRecursive($typeRef) {
        if ($null -eq $typeRef) { return }
        if ($typeRef.IsArray) {
            Add-DtoTypeRecursive $typeRef.GetElementType()
            return
        }
        if ($typeRef.IsGenericInstance) {
            $gi = [Mono.Cecil.GenericInstanceType]$typeRef
            Add-DtoTypeRecursive $gi.ElementType
            foreach ($ga in $gi.GenericArguments) { Add-DtoTypeRecursive $ga }
            return
        }
        $fn = $typeRef.FullName
        if (-not $typeMap.ContainsKey($fn)) { return }
        $td = $typeMap[$fn]
        if ($td.Name.StartsWith('<')) { return }
        # 防止循环引用导致无限递归
        if (-not $visitedDto.Add($fn)) { return }
        if ($td.IsEnum) {
            Add-TypeProtect $fn @('fields')
            return
        }
        # 仅保留 DTO 类名与属性/字段，私有业务方法照常混淆
        Add-TypeProtect $fn @('properties', 'fields')
        $script:statDtoCount++
        if ($td.HasFields) {
            foreach ($f in $td.Fields) {
                if ($f.IsStatic) { continue }
                Add-DtoTypeRecursive $f.FieldType
            }
        }
        if ($td.HasProperties) {
            foreach ($p in $td.Properties) {
                Add-DtoTypeRecursive $p.PropertyType
            }
        }
    }

    # 1. 提取 WinForms *.resources 资源清单对应的宿主类型名
    $resTypeNames = New-Object System.Collections.Generic.HashSet[string]
    foreach ($res in $mod.Resources) {
        if ($res.Name -like '*.resources' -and $res.Name -notlike '*.g.resources') {
            $resTypeNames.Add($res.Name.Substring(0, $res.Name.Length - '.resources'.Length)) | Out-Null
        }
    }

    # 2. 建立方法名 -> 声明类型列表索引供 DLR 调用点回溯匹配
    $origMemberTypes = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[Mono.Cecil.TypeDefinition]]'
    foreach ($t in $allTypes) {
        if ($t.Name.StartsWith('<')) { continue }
        foreach ($m in $t.Methods) {
            if ($m.IsSpecialName) { continue }
            if (-not $origMemberTypes.ContainsKey($m.Name)) {
                $origMemberTypes[$m.Name] = New-Object System.Collections.Generic.List[Mono.Cecil.TypeDefinition]
            }
            $origMemberTypes[$m.Name].Add($t)
        }
    }

    # 3. 逐类型扫描 6 类精准豁免特征
    $jsonAttrNames = @('JsonPropertyNameAttribute', 'JsonPropertyAttribute', 'JsonObjectAttribute', 'DataContractAttribute', 'DataMemberAttribute', 'SerializableAttribute')
    $entryTargets = @('IExcelAddIn', 'ExcelDna.Integration.IExcelAddIn', 'ExcelRibbon', 'ExcelDna.Integration.CustomUI.ExcelRibbon')

    foreach ($t in $allTypes) {
        if ($t.Name.StartsWith('<')) { continue }
        $fn = $t.FullName

        # 3.1 Excel-DNA 入口类、Ribbon 回调类及 [ComVisible(true)] 类全保护
        $isComVisibleTrue = $false
        if ($t.HasCustomAttributes) {
            foreach ($ca in $t.CustomAttributes) {
                if ($ca.AttributeType.Name -eq 'ComVisibleAttribute' -and $ca.ConstructorArguments.Count -gt 0 -and $ca.ConstructorArguments[0].Value -eq $true) {
                    $isComVisibleTrue = $true
                    break
                }
            }
        }
        if ($isComVisibleTrue -or (Test-InheritsOrImplements $t $entryTargets)) {
            Add-TypeProtect $fn @('methods', 'properties', 'fields', 'events')
            $statEntry++
        }

        # 3.2 WinForms .resources 宿主类型仅保护类名
        if ($resTypeNames.Contains($fn)) {
            Add-TypeProtect $fn @('name')
            $statResx++
        }

        # 3.3 枚举类型保护字段名
        if ($t.IsEnum) {
            Add-TypeProtect $fn @('fields')
            $statEnum++
            continue
        }

        # 3.4 含序列化特性的 DTO 类型递归保护属性与字段
        $hasJsonAttr = $false
        if ($t.HasCustomAttributes) {
            foreach ($ca in $t.CustomAttributes) {
                if ($jsonAttrNames -contains $ca.AttributeType.Name) { $hasJsonAttr = $true; break }
            }
        }
        if (-not $hasJsonAttr -and $t.HasProperties) {
            foreach ($p in $t.Properties) {
                if ($p.HasCustomAttributes) {
                    foreach ($ca in $p.CustomAttributes) {
                        if ($jsonAttrNames -contains $ca.AttributeType.Name) { $hasJsonAttr = $true; break }
                    }
                }
                if ($hasJsonAttr) { break }
            }
        }
        if (-not $hasJsonAttr -and $t.HasFields) {
            foreach ($f in $t.Fields) {
                if ($f.HasCustomAttributes) {
                    foreach ($ca in $f.CustomAttributes) {
                        if ($jsonAttrNames -contains $ca.AttributeType.Name) { $hasJsonAttr = $true; break }
                    }
                }
                if ($hasJsonAttr) { break }
            }
        }
        if ($hasJsonAttr) { Add-DtoTypeRecursive $t }

        # 3.5 扫描方法：[ExcelCommand]/[ExcelFunction]、JSON 反序列化泛型实参与 DLR dynamic 调用点
        foreach ($m in $t.Methods) {
            if ($m.HasCustomAttributes) {
                foreach ($ca in $m.CustomAttributes) {
                    $an = $ca.AttributeType.Name
                    if ($an -eq 'ExcelCommandAttribute' -or $an -eq 'ExcelFunctionAttribute') {
                        # 保护声明类名与导出方法名，同类中其余私有辅助方法仍会被混淆
                        Add-TypeProtect $fn @('name')
                        if ($skipMethods.Add("$fn|$($m.Name)")) { $statCmd++ }
                    }
                }
            }
            if (-not $m.HasBody) { continue }
            $ins = $m.Body.Instructions
            for ($i = 0; $i -lt $ins.Count; $i++) {
                $op = $ins[$i]
                if ($op.OpCode.Code -ne [Mono.Cecil.Cil.Code]::Call -and $op.OpCode.Code -ne [Mono.Cecil.Cil.Code]::Callvirt) { continue }
                $mr = $op.Operand -as [Mono.Cecil.MethodReference]
                if ($null -eq $mr) { continue }

                # 识别 JsonSerializer.Deserialize<T> / JsonConvert.DeserializeObject<T> / JToken.ToObject<T>
                if ($mr.IsGenericInstance -and (
                    ($mr.DeclaringType.Name -eq 'JsonSerializer' -and $mr.Name -eq 'Deserialize') -or
                    ($mr.DeclaringType.Name -eq 'JsonConvert' -and $mr.Name -eq 'DeserializeObject') -or
                    ($mr.DeclaringType.Name -eq 'JToken' -and $mr.Name -eq 'ToObject'))) {
                    $gm = [Mono.Cecil.GenericInstanceMethod]$mr
                    foreach ($ga in $gm.GenericArguments) { Add-DtoTypeRecursive $ga }
                }

                # 识别 DLR dynamic 调用点（Binder.InvokeMember）并自动保护目标方法
                if ($mr.DeclaringType.FullName -eq 'Microsoft.CSharp.RuntimeBinder.Binder' -and $mr.Name -eq 'InvokeMember') {
                    $memberName = $null
                    for ($j = $i - 1; $j -ge [Math]::Max(0, $i - 60); $j--) {
                        if ($ins[$j].OpCode.Code -eq [Mono.Cecil.Cil.Code]::Ldstr) {
                            $memberName = [string]$ins[$j].Operand
                            break
                        }
                    }
                    $staticTarget = $null
                    for ($k = $i + 1; $k -lt [Math]::Min($ins.Count, $i + 20); $k++) {
                        if ($ins[$k].OpCode.Code -eq [Mono.Cecil.Cil.Code]::Ldtoken) {
                            $tr = $ins[$k].Operand -as [Mono.Cecil.TypeReference]
                            if ($tr) { $staticTarget = $tr.FullName; break }
                        }
                    }
                    if ([string]::IsNullOrEmpty($memberName) -or -not $origMemberTypes.ContainsKey($memberName)) { continue }
                    $callerRoot = ($fn -split '/')[0]
                    foreach ($dt in $origMemberTypes[$memberName]) {
                        $declRoot = ($dt.FullName -split '/')[0]
                        if (($staticTarget -eq $dt.FullName) -or ($callerRoot -eq $declRoot)) {
                            Add-TypeProtect $dt.FullName @('name')
                            if ($skipMethods.Add("$($dt.FullName)|$memberName")) { $statDlr++ }
                        }
                    }
                }
            }
        }
    }

    # 4. 组装去重排序后的 XML 规则片段
    $sb = New-Object System.Text.StringBuilder
    $sb.AppendLine("    <!-- 以下规则由 Invoke-AutoObfuscar.ps1 通过 Mono.Cecil 自动扫描生成，请勿手工维护 -->") | Out-Null
    foreach ($tfn in ($typeFlags.Keys | Sort-Object)) {
        $fl = $typeFlags[$tfn]
        $escName = [System.Security.SecurityElement]::Escape($tfn)
        $attrs = "name=`"$escName`""
        if ($fl.Contains('methods'))    { $attrs += ' skipMethods="true"' }
        if ($fl.Contains('properties')) { $attrs += ' skipProperties="true"' }
        if ($fl.Contains('fields'))     { $attrs += ' skipFields="true"' }
        if ($fl.Contains('events'))     { $attrs += ' skipEvents="true"' }
        $sb.AppendLine("    <SkipType $attrs />") | Out-Null
    }
    foreach ($sm in ($skipMethods | Sort-Object)) {
        $parts = $sm -split '\|', 2
        $escType = [System.Security.SecurityElement]::Escape($parts[0])
        $escMethod = [System.Security.SecurityElement]::Escape($parts[1])
        $sb.AppendLine("    <SkipMethod type=`"$escType`" name=`"$escMethod`" />") | Out-Null
    }

    Write-Host " -> 自动扫描 [XingRenQuote.dll]: 保护类型 $($typeFlags.Count) 个 (入口/Ribbon/COM=$statEntry, Resx=$statResx, 枚举=$statEnum, DTO=$($script:statDtoCount)), 导出宏=$statCmd, DLR方法=$statDlr" -ForegroundColor Cyan
    $autoRulesXml = $sb.ToString().TrimEnd()
} finally {
    # 立即释放 Cecil 文件句柄，防止锁住 DLL
    $mod.Dispose()
}

# 生成运行时 obfuscar.runtime.xml 并调用 obfuscar.console
$tplText = [System.IO.File]::ReadAllText($TemplatePath, [System.Text.Encoding]::UTF8)
$runtimeText = $tplText.Replace("__IN_PATH__", $inDirFull).Replace("__OUT_PATH__", $outDirFull).Replace("__NUGET_EXCELDNA_DIR__", $nugetExcelDnaDir).Replace("<!-- __AUTO_RULES_XINGRENQUOTE__ -->", $autoRulesXml)
[System.IO.File]::WriteAllText($RuntimeConfigPath, $runtimeText, (New-Object System.Text.UTF8Encoding($false)))

$obfCmd = Get-Command "obfuscar.console" -ErrorAction SilentlyContinue
if (-not $obfCmd) {
    throw "未检测到 obfuscar.console，请先安装 Obfuscar.GlobalTool！"
}
& obfuscar.console $RuntimeConfigPath
if ($LASTEXITCODE -ne 0 -or -not (Test-Path (Join-Path $outDirFull "XingRenQuote.dll"))) {
    throw "Obfuscar 执行失败，未生成 XingRenQuote.dll！"
}
Write-Host " -> XingRenQuote.dll 自动精准混淆完成: $(Join-Path $outDirFull 'XingRenQuote.dll')" -ForegroundColor Green
