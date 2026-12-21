# ============================================================
#  WPS表格工具插件 · 安装/更新脚本
#  参考 WPS 新版加载项标准（12.1.0.16910+ 已限制旧 jsplugins 模式）。
#  v1.0.51：发布前文本梳理——版本号统一为 1.0.51、修正一键安装提示里的过时文件名，
#    安装/卸载逻辑无变化。
#  v1.0.50 重要变更：默认只注册 publish.xml（唯一注册）——
#    WPS 启动时 publish.xml 与 jsplugins.xml 都会读，同名插件在两个文件里
#    各注册一条且 url 不同（真实路径 vs "file:///" 占位），信任记录对不上，
#    每次启动都弹"加载项已被修改，是否继续加载"——这正是 v1.0.49 及以前
#    反复弹窗的根因。本脚本默认不再写 jsplugins.xml，并自动清除旧版写入的
#    条目（清完若文件里没有其他加载项，连空壳文件一起删除）。
#    如需兼容确实只认 jsplugins.xml 的老版 WPS，用 -Legacy 参数运行：
#      powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -Legacy
#  同时注册（默认）：
#    1. publish.xml   —— 新版 WPS 的标准本地加载方式（唯一主注册）
#    2. oem.ini       —— 旧版 WPS 的 JsApiPlugin 开关（尽力而为）
#  插件文件夹按官方约定命名为 etFontTool_版本号（如 etFontTool_1.0.51）
#  重复运行即为“一键更新”：直接覆盖安装。
#  兼容 Win7（PowerShell 2.0）与 Win10。
# ============================================================
param([switch]$Legacy)

$pluginName = "etFontTool"
$version    = "1.0.51"
$helperName = "FtWinOwner"          # 外挂“窗口归属助手”（让关闭窗口后焦点像 WPS 自带对话框一样回到主窗口；v1.0.43 起兼管全局快捷键）

# ---- 兼容 PowerShell 2.0（Win7 默认版本）：$PSScriptRoot 自 PS3 才存在 ----
$scriptRoot = $PSScriptRoot
if (-not $scriptRoot) { $scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $scriptRoot) { $scriptRoot = (Get-Location).Path }
$srcDir = Join-Path $scriptRoot "$pluginName`_$version"

try {
    $psVer = "2.0 或更旧"
    try { $psVer = [string]$PSVersionTable.PSVersion } catch { }
    Write-Host ("PowerShell 版本: " + $psVer)
    Write-Host ""

    if (-not (Test-Path $srcDir)) {
        throw ("未找到插件目录: " + $srcDir + " —— 请确认本脚本与插件文件夹在同一目录（不要单独移动本脚本）。")
    }

    # ---------- 1. 直接覆盖安装插件到 jsaddons（不备份旧版本） ----------
    $jsaddons = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
    New-Item -ItemType Directory -Force -Path $jsaddons | Out-Null
    $destDir = Join-Path $jsaddons "$pluginName`_$version"
    if (Test-Path $destDir) { Remove-Item -Recurse -Force $destDir }
    Copy-Item -Recurse -Force $srcDir $destDir
    # 复制完整性自检（v1.0.49）：缺一个文件宁可报失败，也不能留下"注册在、文件缺"的坏状态
    $required = @("index.html", "settings.html", "ribbon.xml", "macros.json", "execute.html",
                  "js\main.js", "js\rhcfg.js", "js\engine.js", "js\hotkey.js",
                  "helper\FtWinOwner.cs",
                  "icons\ic_chazhao.png", "icons\ic_hanggao.png", "icons\ic_shezhi.png")
    $missing = @($required | Where-Object { -not (Test-Path (Join-Path $destDir $_)) })
    if ($missing.Count -gt 0) {
        throw ("插件文件复制不完整，缺少: " + ($missing -join ", ") +
               "`n       多为 WPS 或杀毒软件占用所致。请完全退出 WPS（含右下角托盘）后重新运行本脚本。")
    }
    Write-Host "[1/4] 插件文件已复制到: " $destDir -ForegroundColor Green

    # ---------- 1b. 编译并启动外挂“窗口归属助手” ----------
    # 作用：插件弹出的【查找替换】窗口一出现，就把它设为 WPS 主窗口的 Owned 窗口；
    # 关闭时 Windows 自动把焦点交还主窗口（与 WPS 自带对话框同机制），彻底消除
    # “关闭后焦点跳到其他程序”及其补丁式“最小化→还原”闪动。
    # 失败不影响插件其余功能（退回轻量激活兜底）。
    $helperDir = Join-Path $env:LOCALAPPDATA "etFontTool"
    $helperExe = Join-Path $helperDir "$helperName.exe"
    $helperOk  = $false
    try {
        New-Item -ItemType Directory -Force -Path $helperDir | Out-Null
        # 先结束正在运行的旧实例，否则文件被占用无法覆盖
        Get-Process -Name $helperName -ErrorAction SilentlyContinue | ForEach-Object {
            try { $_.Kill(); $_.WaitForExit(3000) | Out-Null } catch { }
        }
        $csFile = Join-Path $srcDir "helper\$helperName.cs"
        if (-not (Test-Path $csFile)) { throw "未找到源码 $csFile" }
        # 使用系统自带 .NET Framework 的 csc.exe（Win7/10/11 均有），无需安装任何工具链
        $csc = $null
        foreach ($cand in @(
            (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"),
            (Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe"),
            (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v3.5\csc.exe"),
            (Join-Path $env:WINDIR "Microsoft.NET\Framework\v3.5\csc.exe"))) {
            if (Test-Path $cand) { $csc = $cand; break }
        }
        if (-not $csc) { throw "未找到系统 C# 编译器 csc.exe（.NET Framework 3.5/4.x）" }
        if (Test-Path $helperExe) { Remove-Item -Force $helperExe -ErrorAction SilentlyContinue }
        $cscArgs = '/nologo /target:winexe /platform:anycpu /optimize+ /codepage:65001 /out:"' + $helperExe + '" "' + $csFile + '"'
        # 把编译器输出写到临时文件：失败时原文打印，便于反馈定位
        $cscOut = Join-Path $env:TEMP ("ft_csc_" + [guid]::NewGuid().ToString("N") + ".log")
        $p = Start-Process -FilePath $csc -ArgumentList $cscArgs -NoNewWindow -Wait -PassThru -RedirectStandardOutput $cscOut
        $cscText = ""
        if (Test-Path $cscOut) { try { $cscText = [System.IO.File]::ReadAllText($cscOut, [System.Text.Encoding]::Default) } catch { } }
        if ($p.ExitCode -ne 0 -or -not (Test-Path $helperExe)) {
            $detail = ""
            if ($cscText) { $detail = ($cscText -split "`r?`n" | Where-Object { $_ -match "error" } | Select-Object -First 8) -join "`n       " }
            throw ("csc.exe 编译失败（退出码 " + $p.ExitCode + "）`n       " + $detail)
        }
        $helperOk = $true
        Write-Host ("[外挂] 已编译窗口归属助手: " + $helperExe) -ForegroundColor Green
    } catch {
        Write-Host ("[外挂] 窗口归属助手未安装成功：" + $_.Exception.Message) -ForegroundColor Yellow
        Write-Host "       插件仍可正常使用，仅关闭窗口时的焦点交还退回轻量兜底。" -ForegroundColor Yellow
    }
    if ($helperOk) {
        try {
            # 登录自启（仅当前用户，无需管理员）
            $runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
            if (-not (Test-Path $runKey)) { New-Item -Path $runKey -Force | Out-Null }
            Set-ItemProperty -Path $runKey -Name "etFontToolWinOwner" -Value ('"' + $helperExe + '" /quiet')
            # 立即启动（无需重新登录）
            Start-Process -FilePath $helperExe -ArgumentList "/quiet" | Out-Null
            Start-Sleep -Milliseconds 500
            $running = (Get-Process -Name $helperName -ErrorAction SilentlyContinue) -ne $null
            if ($running) { Write-Host "[外挂] 已注册登录自启并已启动（任务管理器中可见 FtWinOwner.exe）" -ForegroundColor Green }
            else { Write-Host "[外挂] 已注册自启，但本次启动未检测到进程（登录后会自动运行）" -ForegroundColor Yellow }
            # 覆盖安装会先结束旧助手：新快捷键已在上面编译进新版本，无需额外处理；
            # 用户自定义的快捷键保存在 %LOCALAPPDATA%\etFontTool\hotkey.cfg，升级不丢。
        } catch {
            Write-Host ("[外挂] 注册自启失败：" + $_.Exception.Message) -ForegroundColor Yellow
        }
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)

    # ---------- 2. 注册 publish.xml（v1.0.50 起是唯一注册） ----------
    # 同时兼容自闭合 <jsplugin .../> 与成对 <jsplugin ...></jsplugin> 两种旧写法，避免重复登记
    # url 写插件的真实本地路径（file:///C:/Users/.../jsaddons/etFontTool_1.0.51）：
    #   · 社区实测新版 WPS 支持 url 指向解压后的本地文件夹（按此路径直接加载）；
    #   · 首次加载的安全确认弹窗里“加载项地址”会显示这个 url——写真实路径时
    #     弹窗能显示插件来源，不再是含糊的“file://”；
    #   · enable 必须显式写 true，否则部分版本会按“未启用”处理。
    $destUrl = "file:///" + ($destDir -replace '\\', '/')
    $pubEntry = '<jsplugin name="{0}" type="et" url="{1}" version="{2}" enable="true"/>' -f $pluginName, $destUrl, $version
    $pubPattern = '<jsplugin[^>]*name\s*=\s*"' + $pluginName + '"[^>]*(/>|>\s*</jsplugin>)\s*'
    # 清理 jsplugins.xml 残留条目用：比 $pubPattern 更稳（成对标签中间允许任意内容，
    # 与 uninstall.ps1 的移除正则同款），能匹配任意 url 写法的本插件条目
    $cleanupPattern = '<jsplugin[^>]*name\s*=\s*"' + $pluginName + '"[^>]*?(/>|>[\s\S]*?</jsplugin>)\s*'
    $pubPath = Join-Path $jsaddons "publish.xml"
    $pubBak = $null
    if (Test-Path $pubPath) {
        # 修改前备份，避免正则替换破坏其他加载项的注册信息
        $pubBak = $pubPath + ".bak." + (Get-Date -Format "yyyyMMddHHmmss")
        Copy-Item $pubPath $pubBak -ErrorAction SilentlyContinue
        $content = [System.IO.File]::ReadAllText($pubPath)
        if ($content -match ('name\s*=\s*"' + $pluginName + '"')) {
            $content = $content -replace $pubPattern, $pubEntry
        } elseif ($content -match "</jsplugins>") {
            $content = $content -replace "</jsplugins>", ("    " + $pubEntry + "
</jsplugins>")
        } else {
            $content = $content + "
    " + $pubEntry + "
"
        }
        [System.IO.File]::WriteAllText($pubPath, $content, $utf8NoBom)
        # 写入后校验 XML；失败则恢复备份
        try { [xml]$pubCheck = [System.IO.File]::ReadAllText($pubPath) }
        catch {
            if ($pubBak -and (Test-Path $pubBak)) { Copy-Item $pubBak $pubPath -Force }
            throw ("publish.xml 写入后校验失败，已恢复备份：" + $_.Exception.Message)
        }
        # 校验通过：备份使命已完成，删除本次 .bak（避免备份文件无限累积）
        if ($pubBak -and (Test-Path $pubBak)) { Remove-Item -Force $pubBak -ErrorAction SilentlyContinue }
        Write-Host "[2/4] 已合并注册到 publish.xml（保留原有加载项）" -ForegroundColor Green
    } else {
        $xml = '<?xml version="1.0" encoding="UTF-8"?>' + "
" +
               "<jsplugins>" + "
" +
               "    $pubEntry" + "
" +
               "</jsplugins>"
        [System.IO.File]::WriteAllText($pubPath, $xml, $utf8NoBom)
        Write-Host "[2/4] 已创建 publish.xml 并注册加载项" -ForegroundColor Green
    }

    # ---------- 3. jsplugins.xml 处理（v1.0.50 重写：默认清理，-Legacy 才写入） ----------
    # WPS 启动时 publish.xml 与 jsplugins.xml 都会读。v1.0.49 及以前本脚本在两个
    # 文件里各注册一条（url 还不一样：真实路径 vs "file:///" 占位），同名插件双注册
    # 导致 WPS 每次启动都判“加载项已被修改、是否继续加载”。修复：
    #   · 默认（不带 -Legacy）：从 jsplugins.xml 清除本插件条目；清完若文件里不再有
    #     任何加载项条目，连空壳文件一起删除——publish.xml 成为唯一注册。
    #   · -Legacy：兼容确实只认 jsplugins.xml 的老版 WPS，写入/合并本插件条目
    #     （旧版按 name_version 解析同目录文件夹，url 用占位写法即可）。
    $xmlPath = Join-Path $jsaddons "jsplugins.xml"
    if ($Legacy) {
        $legacyEntry = '<jsplugin name="{0}" type="et" url="file:///" version="{1}" enable="true"/>' -f $pluginName, $version
        $xmlBak = $null
        if (Test-Path $xmlPath) {
            # 修改前备份，避免正则替换破坏其他加载项的注册信息
            $xmlBak = $xmlPath + ".bak." + (Get-Date -Format "yyyyMMddHHmmss")
            Copy-Item $xmlPath $xmlBak -ErrorAction SilentlyContinue
            $content = [System.IO.File]::ReadAllText($xmlPath)
            if ($content -match ('name\s*=\s*"' + $pluginName + '"')) {
                $content = $content -replace $pubPattern, $legacyEntry
            } elseif ($content -match "</jsplugins>") {
                $content = $content -replace "</jsplugins>", ("    " + $legacyEntry + "
</jsplugins>")
            } else {
                $content = $content + "
    " + $legacyEntry + "
"
            }
            [System.IO.File]::WriteAllText($xmlPath, $content, $utf8NoBom)
            # 写入后校验 XML；失败则恢复备份
            try { [xml]$xmlCheck = [System.IO.File]::ReadAllText($xmlPath) }
            catch {
                if ($xmlBak -and (Test-Path $xmlBak)) { Copy-Item $xmlBak $xmlPath -Force }
                throw ("jsplugins.xml 写入后校验失败，已恢复备份：" + $_.Exception.Message)
            }
            # 校验通过：删除本次 .bak（避免备份文件无限累积）
            if ($xmlBak -and (Test-Path $xmlBak)) { Remove-Item -Force $xmlBak -ErrorAction SilentlyContinue }
            Write-Host "[3/4] 已合并注册到 jsplugins.xml（-Legacy 老版 WPS 兼容）" -ForegroundColor Green
        } else {
            $xml = '<?xml version="1.0" encoding="UTF-8"?>' + "
" +
                   "<jsplugins>" + "
" +
                   "    $legacyEntry" + "
" +
                   "</jsplugins>"
            [System.IO.File]::WriteAllText($xmlPath, $xml, $utf8NoBom)
            Write-Host "[3/4] 已创建 jsplugins.xml（-Legacy 老版 WPS 兼容）" -ForegroundColor Green
        }
    } elseif (Test-Path $xmlPath) {
        # 默认路径：清除本插件在 jsplugins.xml 里的残留注册（v1.0.49 及以前写入的）
        $removed = $false
        $xmlError = $null
        try {
            $content = [System.IO.File]::ReadAllText($xmlPath)
            $cleaned = $content -replace $cleanupPattern, ""
            if ($cleaned -ne $content) {
                # 判空注意：根元素 <jsplugins> 也含子串 "<jsplugin"，必须用
                # "后跟空白/收尾符"的边界判定，并兼顾 jspluginonline 条目
                if ($cleaned -notmatch '<jsplugin(online)?(?=[\s>/])') {
                    # 清完已无任何加载项条目：删除整个空壳文件（只会干扰 WPS 的加载判断）
                    Remove-Item -Force $xmlPath -ErrorAction SilentlyContinue
                    if (Test-Path $xmlPath) {
                        [System.IO.File]::WriteAllText($xmlPath, $cleaned, $utf8NoBom)
                        Write-Host "[3/4] 已从 jsplugins.xml 移除本插件条目（文件被占用未能删除）" -ForegroundColor Yellow
                    } else {
                        Write-Host "[3/4] 已移除本插件在 jsplugins.xml 的条目；文件无其他加载项，空壳一并删除" -ForegroundColor Green
                    }
                } else {
                    [System.IO.File]::WriteAllText($xmlPath, $cleaned, $utf8NoBom)
                    Write-Host "[3/4] 已从 jsplugins.xml 移除本插件条目（保留其他加载项）" -ForegroundColor Green
                }
                $removed = $true
            }
        } catch {
            $xmlError = $_.Exception.Message
            Write-Host ("[3/4] jsplugins.xml 清理失败（可能被运行中的 WPS 占用）：" + $xmlError) -ForegroundColor Yellow
        }
        if (-not $removed -and -not $xmlError) { Write-Host "[3/4] jsplugins.xml 无本插件条目，无需清理" -ForegroundColor Green }
    } else {
        Write-Host "[3/4] 无 jsplugins.xml，publish.xml 为唯一注册（推荐）" -ForegroundColor Green
    }

    # ---------- 3b. 注册自检（v1.0.50）：publish.xml 必须指向本次版本；jsplugins.xml
    #               默认必须已无本插件条目（-Legacy 时必须已含本次版本），否则报失败 ----------
    # 教训：先删旧目录后写注册，一旦注册写入失败（如被运行中的 WPS 占用），
    # 就会留下"注册指向已删除目录"的坏状态——图标变问号、页面 ERR_FILE_NOT_FOUND。
    $pubRaw = [System.IO.File]::ReadAllText($pubPath)
    if (-not ($pubRaw -match [regex]::Escape($destUrl))) {
        throw ("publish.xml 未包含本次安装路径 " + $destUrl + "（可能被运行中的 WPS 占用）。" +
               "`n       本次未删除任何旧版本目录，插件仍可用旧版运行；请完全退出 WPS 后重新运行本脚本。")
    }
    if ($Legacy) {
        if (-not (Test-Path $xmlPath)) {
            throw ("jsplugins.xml 未能创建（可能被运行中的 WPS 占用）。" +
                   "`n       本次未删除任何旧版本目录，插件仍可用旧版运行；请完全退出 WPS 后重新运行本脚本。")
        }
        $xmlRaw = [System.IO.File]::ReadAllText($xmlPath)
        $legacyNeed = 'name\s*=\s*"' + $pluginName + '"[^>]*version\s*=\s*"' + $version + '"'
        if (-not ($xmlRaw -match $legacyNeed)) {
            throw ("jsplugins.xml 未包含 " + $pluginName + "_" + $version + " 的注册信息（可能被运行中的 WPS 占用）。" +
                   "`n       本次未删除任何旧版本目录，插件仍可用旧版运行；请完全退出 WPS 后重新运行本脚本。")
        }
    } elseif (Test-Path $xmlPath) {
        $xmlRaw = [System.IO.File]::ReadAllText($xmlPath)
        if ($xmlRaw -match ('name\s*=\s*"' + $pluginName + '"')) {
            throw ("jsplugins.xml 仍残留本插件的注册条目（可能被运行中的 WPS 占用，清理未落盘）。" +
                   "`n       同名双注册正是每次开机都弹【加载项已被修改】的根因；" +
                   "`n       本次未删除任何旧版本目录，插件仍可用旧版运行；请完全退出 WPS 后重新运行本脚本。")
        }
        Write-Host "[自检] publish.xml 已指向本次版本；jsplugins.xml 无本插件条目（单注册）" -ForegroundColor Green
    } else {
        Write-Host "[自检] publish.xml 已指向本次版本；jsplugins.xml 不存在（单注册）" -ForegroundColor Green
    }

    # ---------- 3c. 清理旧版本目录（v1.0.49 起移到注册自检之后：注册落地了才准删旧的） ----------
    Get-ChildItem $jsaddons -ErrorAction SilentlyContinue | Where-Object {
        $_.PSIsContainer -and $_.Name -like ($pluginName + "_*") -and $_.Name -ne ($pluginName + "_" + $version)
    } | ForEach-Object {
        Remove-Item -Recurse -Force $_.FullName -ErrorAction SilentlyContinue
        if (Test-Path $_.FullName) {
            Write-Host ("[清理] 旧版本目录未能删除（可能被占用，不影响使用）: " + $_.Name) -ForegroundColor Yellow
        } else {
            Write-Host ("[清理] 已移除旧版本目录: " + $_.Name) -ForegroundColor Yellow
        }
    }

    # ---------- 4. 尝试启用 oem.ini 开关（仅对旧版 WPS 有意义，失败不影响安装） ----------
    $iniUpdated = 0
    $iniDirs = @()
    $localKing = Join-Path $env:LOCALAPPDATA "Kingsoft\WPS Office"
    if (Test-Path $localKing) {
        # 兼容 PS2.0：-Directory 自 PS3 才有，改用 PSIsContainer 过滤
        Get-ChildItem $localKing -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer } | ForEach-Object {
            $p = Join-Path $_.FullName "office6\cfgs"
            if (Test-Path $p) { $iniDirs += $p }
        }
    }
    foreach ($root in @("C:\Program Files (x86)\Kingsoft\WPS Office", "C:\Program Files\Kingsoft\WPS Office")) {
        if (Test-Path $root) {
            Get-ChildItem $root -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer } | ForEach-Object {
                $p = Join-Path $_.FullName "office6\cfgs"
                if (Test-Path $p) { $iniDirs += $p }
            }
        }
    }
    foreach ($cfg in $iniDirs) {
        $ini = Join-Path $cfg "oem.ini"
        try {
            if (-not (Test-Path $ini)) {
                [System.IO.File]::WriteAllText($ini, "[Support]
JsApiPlugin=true
", [System.Text.Encoding]::Default)
                $iniUpdated++
                continue
            }
            $content = [System.IO.File]::ReadAllText($ini, [System.Text.Encoding]::Default)
            if ($content -match "(?m)^\s*JsApiPlugin\s*=") {
                $content = $content -replace "(?m)^(\s*JsApiPlugin\s*=\s*).*$", "`$1true"
            } elseif ($content -match "(?m)^\s*\[Support\]\s*$") {
                $content = $content -replace "(?m)^(\s*\[Support\]\s*)$", ("`$1
JsApiPlugin=true")
            } else {
                $content = $content + "
[Support]
JsApiPlugin=true
"
            }
            [System.IO.File]::WriteAllText($ini, $content, [System.Text.Encoding]::Default)
            $iniUpdated++
        } catch {
            # 无写入权限（如 Program Files 需管理员），跳过
        }
    }
    if ($iniUpdated -gt 0) {
        Write-Host ("[4/4] 已启用 oem.ini 加载项开关（" + $iniUpdated + " 处）") -ForegroundColor Green
    } else {
        Write-Host "[4/4] 跳过 oem.ini（新版 WPS 无需此步骤，不影响使用）" -ForegroundColor Yellow
    }

    # ---------- 5. 清理旧的散装安装残留（旧版包把文件装在 jsplugins 目录） ----------
    $oldJsplugins = Join-Path $env:APPDATA "kingsoft\wps\jsplugins"
    if (Test-Path (Join-Path $oldJsplugins "etFontTool")) {
        Remove-Item -Recurse -Force (Join-Path $oldJsplugins "etFontTool") -ErrorAction SilentlyContinue
        Write-Host "[清理] 已移除旧版散装安装残留（jsplugins\etFontTool）" -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host " [校验] 插件文件完整、publish.xml 已指向 " $pluginName "_" $version -ForegroundColor Green
    Write-Host " 安装完成！请退出所有表格后，重新打开任意表格即可。" -ForegroundColor Cyan
    Write-Host " 注意：" -ForegroundColor Cyan
    Write-Host " · 打开任意 WPS 表格文件，顶部出现【表格工具】选项卡；" -ForegroundColor Cyan
    Write-Host " · 本次已改为单注册（只留 publish.xml）。装完第一次打开 WPS 可能还会弹" -ForegroundColor Cyan
    Write-Host "   一次【加载项已被修改】，点【允许/继续】即可——这是版本切换的最后一次；" -ForegroundColor Cyan
    Write-Host "   之后重启电脑、重启 WPS 都不应再弹。若仍反复弹，请截图反馈开发者。" -ForegroundColor Cyan
    if (-not $Legacy) {
        Write-Host " · 若某些老版本 WPS 不加载本插件（无选项卡），可用下面的命令启用旧模式注册：" -ForegroundColor Cyan
        Write-Host "   powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -Legacy" -ForegroundColor Cyan
    }
    Write-Host " · 后续更新新版本：直接再运行本脚本即可（直接覆盖安装）。" -ForegroundColor Cyan
    if ($helperOk) {
        Write-Host " · 已安装窗口归属助手 FtWinOwner.exe（随登录自启，负责让关闭查找替换窗口后焦点回到 WPS）。" -ForegroundColor Cyan
        Write-Host " · 全局快捷键默认 Ctrl+Alt+F：WPS 窗口在前台时按下即弹出【查找替换】；可在【表格工具 → 设置】中修改或停用。" -ForegroundColor Cyan
    } else {
        Write-Host " · 窗口归属助手未安装成功：关闭查找替换窗口后的焦点交还仅靠轻量兜底，全局快捷键不可用（详见上方黄色提示）。" -ForegroundColor Yellow
    }
    Write-Host "============================================" -ForegroundColor Cyan
} catch {
    $script:installFailed = $true
    Write-Host ""
    Write-Host "============================================" -ForegroundColor Red
    Write-Host " 安装失败，错误信息如下：" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Host "============================================" -ForegroundColor Red
    Write-Host "请将以上红字截图反馈给开发者，以便定位问题。" -ForegroundColor Yellow
} finally {
    Write-Host ""
    Read-Host "按回车键退出"
    if ($script:installFailed) { exit 1 }
}
