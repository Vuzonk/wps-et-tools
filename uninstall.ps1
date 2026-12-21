# ============================================================
#  WPS表格工具插件 · 卸载脚本
#  兼容 Win7（PowerShell 2.0）与 Win10
# ============================================================

$pluginName = "etFontTool"

try {
    # 检测 WPS 是否正在运行（卸载时文件可能被占用）
    $wpsProcs = @()
    foreach ($procName in @("wps", "et", "wpp", "wpscloudsvr")) {
        $p = Get-Process -Name $procName -ErrorAction SilentlyContinue
        if ($p) { $wpsProcs += $p }
    }
    if ($wpsProcs.Count -gt 0) {
        Write-Host "[警告] 检测到 WPS 正在运行。卸载可能因文件被占用而不完整；" -ForegroundColor Yellow
        Write-Host "       建议先完全退出 WPS（含右下角托盘图标）再继续。" -ForegroundColor Yellow
    }

    $jsaddons = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
    if (-not (Test-Path $jsaddons)) {
        Write-Host "未找到加载项目录，可能尚未安装。" -ForegroundColor Yellow
    } else {
        Get-ChildItem $jsaddons -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer -and $_.Name -like ($pluginName + "_*") } | ForEach-Object {
            Remove-Item -Recurse -Force $_.FullName
            Write-Host ("已删除插件文件夹: " + $_.FullName) -ForegroundColor Green
        }
        # 清理本插件安装脚本生成的 .bak 备份文件（安装成功后即已删除，
        # 此处兜底清理历史版本遗留的累积备份）
        foreach ($bakPattern in @("publish.xml.bak.*", "jsplugins.xml.bak.*")) {
            Get-ChildItem $jsaddons -Filter $bakPattern -ErrorAction SilentlyContinue | ForEach-Object {
                Remove-Item -Force $_.FullName -ErrorAction SilentlyContinue
                Write-Host ("[清理] 已删除备份文件: " + $_.Name) -ForegroundColor Yellow
            }
        }

        foreach ($xmlName in @("publish.xml", "jsplugins.xml")) {
            $xmlPath = Join-Path $jsaddons $xmlName
            if (Test-Path $xmlPath) {
                $content = [System.IO.File]::ReadAllText($xmlPath)
                # 同时匹配自闭合 <jsplugin .../> 与成对 <jsplugin ...>...</jsplugin>
                $new = $content -replace ('<jsplugin[^>]*name\s*=\s*"' + $pluginName + '"[^>]*?(/>|>[\s\S]*?</jsplugin>)\s*'), ""
                if ($new -ne $content) {
                    [System.IO.File]::WriteAllText($xmlPath, $new, (New-Object System.Text.UTF8Encoding($false)))
                    Write-Host ("已从 " + $xmlName + " 移除注册信息") -ForegroundColor Green
                }
                # v1.0.50：移除后若文件里已无任何加载项条目，空壳文件一并删除
                # （同名双注册/空壳清单会干扰 WPS 的加载判断；根元素 <jsplugins>
                #   也含子串 "<jsplugin"，必须用边界判定并兼顾 jspluginonline）
                $after = [System.IO.File]::ReadAllText($xmlPath)
                if ($after -notmatch '<jsplugin(online)?(?=[\s>/])') {
                    Remove-Item -Force $xmlPath -ErrorAction SilentlyContinue
                    if (-not (Test-Path $xmlPath)) {
                        Write-Host ($xmlName + " 已无任何加载项条目，空壳文件一并删除") -ForegroundColor Yellow
                    }
                }
            }
        }
    }
    # 顺带清理旧版散装安装残留
    $oldJsplugins = Join-Path $env:APPDATA "kingsoft\wps\jsplugins"
    if (Test-Path (Join-Path $oldJsplugins "etFontTool")) {
        Remove-Item -Recurse -Force (Join-Path $oldJsplugins "etFontTool") -ErrorAction SilentlyContinue
        Write-Host "已清理旧版散装安装残留（jsplugins\etFontTool）" -ForegroundColor Green
    }

    # 移除外挂“窗口归属助手”：结束进程 → 删除自启项 → 删除程序文件
    try {
        Get-Process -Name "FtWinOwner" -ErrorAction SilentlyContinue | ForEach-Object {
            try { $_.Kill(); $_.WaitForExit(3000) | Out-Null } catch { }
        }
        $runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
        if (Test-Path $runKey) {
            $v = Get-ItemProperty -Path $runKey -Name "etFontToolWinOwner" -ErrorAction SilentlyContinue
            if ($v) {
                Remove-ItemProperty -Path $runKey -Name "etFontToolWinOwner" -ErrorAction SilentlyContinue
                Write-Host "已移除窗口归属助手自启项" -ForegroundColor Green
            }
        }
        $helperDir = Join-Path $env:LOCALAPPDATA "etFontTool"
        if (Test-Path $helperDir) {
            Remove-Item -Recurse -Force $helperDir -ErrorAction SilentlyContinue
            if (-not (Test-Path $helperDir)) { Write-Host "已删除窗口归属助手: " $helperDir -ForegroundColor Green }
            else { Write-Host ("[提示] 助手目录未能完全删除（可能被占用），可稍后手动删除: " + $helperDir) -ForegroundColor Yellow }
        }
    } catch {
        Write-Host ("[提示] 清理窗口归属助手时出错：" + $_.Exception.Message) -ForegroundColor Yellow
    }
    Write-Host ""
    Write-Host "卸载完成。请完全退出 WPS（含托盘图标）后重新打开。" -ForegroundColor Cyan
} catch {
    $script:uninstallFailed = $true
    Write-Host ""
    Write-Host "卸载失败：" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
} finally {
    Write-Host ""
    Read-Host "按回车键退出"
    if ($script:uninstallFailed) { exit 1 }
}
