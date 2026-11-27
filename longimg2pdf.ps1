<#
.SYNOPSIS
    长截图批量切分并保存为标准 A4（可自定义纸张）打印 PDF
.DESCRIPTION
    把任意高度的长截图（微信聊天记录、网页长截图、账单等）按比例缩放后
    自动分页，输出每一页都是精确物理尺寸（如 210x297 mm）的 PDF，
    直接 A4 打印即可，不需要再在打印对话框里缩放。

    关键坑（本项目最初的问题）：
    ImageMagick 生成 PDF 时，页面物理尺寸由图片的 density 元数据（数值 + 单位）
    决定，而不是像素数。源截图常带 PixelsPerCentimeter 单位，若只写 -density 300
    而不写 -units PixelsPerInch，300 会被当成 300 px/cm（=762 px/inch），
    或者单位丢失后回退到默认 96 dpi，导致 2480x3508 px 被写成 1860x2631 pt
    （约 655x928 mm）——这就是“PDF 高度特别高”的根本原因。
    本脚本对每一张分页和最终 PDF 都强制 -units PixelsPerInch -density <dpi>。

.NOTES
    依赖：ImageMagick 7（magick.exe）
    配置：同目录 config.ini
    用法：双击 run.bat，或 powershell -ExecutionPolicy Bypass -File longimg2pdf.ps1
    编码：本文件必须保存为 UTF-8 with BOM，否则 Windows PowerShell 5.1 中文会乱码报错
#>

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptDir

# ==================== 简易 INI 解析 ====================
function Read-Ini {
    param([string]$Path)
    $ini = @{}
    $section = ''
    foreach ($raw in Get-Content $Path -Encoding UTF8) {
        $line = $raw.Trim()
        if ($line -eq '' -or $line.StartsWith(';') -or $line.StartsWith('#')) { continue }
        if ($line -match '^\[(.+)\]$') {
            $section = $Matches[1].Trim()
            if (-not $ini.ContainsKey($section)) { $ini[$section] = @{} }
        }
        elseif ($line -match '^(.*?)=(.*)$' -and $section) {
            $ini[$section][$Matches[1].Trim()] = $Matches[2].Trim()
        }
    }
    return $ini
}

function Get-Cfg {
    param($Cfg, [string]$Section, [string]$Key, $Default)
    if ($Cfg.ContainsKey($Section) -and $Cfg[$Section].ContainsKey($Key) -and "$($Cfg[$Section][$Key])" -ne '') {
        return $Cfg[$Section][$Key]
    }
    return $Default
}

# ---------- 交互能力探测（换电脑 / CI / 管道重定向时不能阻塞） ----------
function Test-PromptAvailable {
    try {
        if (-not [Environment]::UserInteractive) { return $false }
        if ([Console]::IsInputRedirected) { return $false }
        return $true
    }
    catch { return $false }
}
function Test-InteractiveConsole {
    try {
        if (-not [Environment]::UserInteractive) { return $false }
        if ([Console]::IsInputRedirected -or [Console]::IsOutputRedirected) { return $false }
        return $true
    }
    catch { return $false }
}
function Pause-IfInteractive {
    param([string]$Prompt = '按 Enter 退出')
    if (Test-PromptAvailable) { Read-Host $Prompt | Out-Null }
}

$iniFile = Join-Path $scriptDir 'config.ini'
if (-not (Test-Path $iniFile)) {
    Write-Host '[错误] 找不到 config.ini，请把它和本脚本放在同一目录' -ForegroundColor Red
    Pause-IfInteractive
    exit 1
}
$cfg = Read-Ini $iniFile

# 可选覆盖：config.local.ini（放机器专属路径，已被 .gitignore 忽略，不会提交）
$localIni = Join-Path $scriptDir 'config.local.ini'
if (Test-Path $localIni) {
    $over = Read-Ini $localIni
    foreach ($sec in $over.Keys) {
        if (-not $cfg.ContainsKey($sec)) { $cfg[$sec] = @{} }
        foreach ($k in $over[$sec].Keys) { $cfg[$sec][$k] = $over[$sec][$k] }
    }
    Write-Host "已加载本地覆盖配置：config.local.ini" -ForegroundColor DarkGray
}

# ==================== 读取配置 ====================
$magickCfg   = Get-Cfg $cfg 'ToolPath' 'magickExePath' 'magick'
$imgExtRaw   = Get-Cfg $cfg 'Image'    'imgExtensions' '.png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff'
$paperKey    = (Get-Cfg $cfg 'Page'    'paper'         'a4')      -as [string]
$orientCfg   = (Get-Cfg $cfg 'Page'    'orientation'   'auto')    -as [string]
$dpi         = [int](Get-Cfg $cfg 'Page' 'dpi'         300)
$marginMm    = [double](Get-Cfg $cfg 'Page' 'marginMm' 0)
$overlap     = [int](Get-Cfg $cfg 'Page' 'overlap'     60)
$padLastPage = [bool]::Parse((Get-Cfg $cfg 'Page' 'padLastPage' 'true'))
$useJpeg     = [bool]::Parse((Get-Cfg $cfg 'Encode' 'useJpeg' 'true'))
$jpegQuality = [int](Get-Cfg $cfg 'Encode' 'jpegQuality' 85)
$outDirCfg   = Get-Cfg $cfg 'Output'   'outputDir'     ''
$interactive = [bool]::Parse((Get-Cfg $cfg 'Runtime' 'interactive' 'true'))
$timeoutSec  = [int](Get-Cfg $cfg 'Runtime' 'timeoutSec' 5)
$defaultSel  = Get-Cfg $cfg 'Runtime'  'defaultSelect' 3

$imgExts = $imgExtRaw -split ',' | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ }

# ==================== 纸张尺寸表（毫米）====================
$paperSizes = @{
    a4     = @(210.0, 297.0)
    a3     = @(297.0, 420.0)
    a5     = @(148.0, 210.0)
    letter = @(215.9, 279.4)
    legal  = @(215.9, 355.6)
    b5     = @(176.0, 250.0)
}
$paperKey = $paperKey.ToLower()
if (-not $paperSizes.ContainsKey($paperKey)) {
    Write-Host "[错误] config.ini 中 paper=$paperKey 不支持，可选：$($paperSizes.Keys -join ' / ')" -ForegroundColor Red
    Pause-IfInteractive
    exit 1
}

function Get-PagePx {
    param([string]$Paper, [string]$Orient, [int]$Dpi, [double]$MarginMm)
    $dim = $script:paperSizes[$Paper]
    $wMm = $dim[0]; $hMm = $dim[1]
    if ($Orient -eq 'landscape') { $t = $wMm; $wMm = $hMm; $hMm = $t }
    $pxPerMm = $Dpi / 25.4
    [pscustomobject]@{
        PageW     = [int][math]::Round($wMm * $pxPerMm)
        PageH     = [int][math]::Round($hMm * $pxPerMm)
        ContentW  = [int][math]::Round(($wMm - 2 * $MarginMm) * $pxPerMm)
        ContentH  = [int][math]::Round(($hMm - 2 * $MarginMm) * $pxPerMm)
        MarginPx  = [int][math]::Round($MarginMm * $pxPerMm)
        PaperWmm  = $wMm
        PaperHmm  = $hMm
    }
}

# ==================== 定位 magick.exe ====================
function Find-MagickInDirs {
    param([string[]]$Patterns)
    foreach ($r in ($Patterns | Where-Object { $_ } | Select-Object -Unique)) {
        $hit = Get-Item -Path $r -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
        if (-not $hit) { continue }
        $exe = if ($hit.PSIsContainer) { "$($hit.FullName)\magick.exe" } else { $hit.FullName }
        if (Test-Path $exe) { return $exe }
    }
    return $null
}

function Resolve-Magick {
    param([string]$CfgValue)

    # 1) 配置里写的完整路径
    if ($CfgValue -and $CfgValue -ne 'magick' -and (Test-Path $CfgValue)) { return $CfgValue }
    # 2) 配置里写的命令名 / 裸 magick 在 PATH 中
    if ($CfgValue -and (Get-Command $CfgValue -ErrorAction SilentlyContinue)) { return $CfgValue }
    if (Get-Command 'magick' -ErrorAction SilentlyContinue) { return 'magick' }

    # 3) 脚本同级目录下的便携版（最省心的“绿色部署”：把 ImageMagick 文件夹放脚本旁边即可）
    $sb = $scriptDir.TrimEnd('\')
    $exe = Find-MagickInDirs @("$sb\ImageMagick*\magick.exe", "$sb\tools\ImageMagick*\magick.exe", "$sb\magick.exe", "$sb\bin\magick.exe")
    if ($exe) { return $exe }

    # 4) 注册表卸载信息（官方安装器会写 InstallLocation / DisplayIcon）
    $regKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    foreach ($k in $regKeys) {
        $item = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue |
                Where-Object { $_.DisplayName -match 'ImageMagick' } |
                Select-Object -First 1
        if (-not $item) { continue }
        foreach ($cand in @($item.InstallLocation, $item.DisplayIcon)) {
            if (-not $cand) { continue }
            $cand = ($cand -replace '"', '').Trim()
            if ($cand -match '(?i)^(.*magick\.exe)$' -and (Test-Path $Matches[1])) { return $Matches[1] }
            $cand = $cand.TrimEnd('\')
            if ($cand -and (Test-Path "$cand\magick.exe")) { return "$cand\magick.exe" }
        }
    }

    # 5) 常见安装位置：环境变量目录 + 各磁盘的常见子目录（深度 2 层，避免全盘扫描太慢）
    $roots = New-Object System.Collections.Generic.List[string]
    $envBases = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:LOCALAPPDATA, $env:ChocolateyInstall, $env:USERPROFILE, $env:APPDATA) |
                Where-Object { $_ -and (Test-Path $_) }
    foreach ($b in $envBases) {
        $bb = $b.TrimEnd('\')
        foreach ($sub in @('', '\Programs', '\bin', '\Tools', '\Dev', '\Portable', '\Software', '\Downloads')) {
            $roots.Add("$bb$sub\ImageMagick*\magick.exe")
        }
    }
    foreach ($root in (Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue).Root) {
        $dd = $root.TrimEnd('\')
        foreach ($sub in @('\Program Files', '\Program Files (x86)', '\Tools', '\Dev', '\Portable', '\Software', '\ImageMagick')) {
            $roots.Add("$dd$sub\ImageMagick*\magick.exe")
        }
        # 再深一层：D:\Document\Dev\ImageMagick-xxx 这类“文档/开发目录里的便携版”
        foreach ($mid in @('\Document', '\Documents', '\Developer', '\Work', '\Soft', '\Green', '\Program')) {
            foreach ($inner in @('\Dev', '\Tools', '\ImageMagick', '\Portable', '\Software')) {
                $roots.Add("$dd$mid$inner\ImageMagick*\magick.exe")
            }
            $roots.Add("$dd$mid\ImageMagick*\magick.exe")
        }
    }
    $exe = Find-MagickInDirs $roots.ToArray()
    if ($exe) { return $exe }

    # 6) 兜底：让用户手动指定，并自动写回 config.ini（换电脑只需一次）
    Write-Host '[提示] 自动搜索未找到 ImageMagick。' -ForegroundColor Yellow
    Write-Host '       可去 https://imagemagick.org/ 下载（Portable 版解压即用），' -ForegroundColor Yellow
    Write-Host '       然后把 magick.exe 的完整路径粘贴到下面（或直接填 config.ini 的 magickExePath）。' -ForegroundColor Yellow
    if (-not (Test-PromptAvailable)) { return $null }
    for ($try = 1; $try -le 3; $try++) {
        $inputPath = Read-Host "请输入 magick.exe 完整路径（第 $try/3 次，直接回车跳过）"
        if (-not $inputPath) { break }
        $inputPath = $inputPath.Trim().Trim('"')
        if ($inputPath -match '(?i)^(.*magick\.exe)$' -and (Test-Path $Matches[1])) {
            Save-MagickPath $iniFile $Matches[1]
            Write-Host "已自动写入 config.ini：magickExePath=$Matches[1]" -ForegroundColor Green
            return $Matches[1]
        }
        if (Test-Path $inputPath) {
            $dir = (Get-Item $inputPath).DirectoryName
            if (Test-Path "$dir\magick.exe") {
                Save-MagickPath $iniFile "$dir\magick.exe"
                Write-Host "已自动写入 config.ini：magickExePath=$dir\magick.exe" -ForegroundColor Green
                return "$dir\magick.exe"
            }
        }
        Write-Host '  路径无效，请重新输入。' -ForegroundColor Red
    }
    return $null
}

# 只替换 magickExePath 那一行，保留 config.ini 其余内容与注释
function Save-MagickPath {
    param([string]$IniPath, [string]$ExePath)
    try {
        $lines = @(Get-Content $IniPath -Encoding UTF8)
        $done = $false
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match '^\s*magickExePath\s*=') {
                $lines[$i] = "magickExePath=$ExePath"
                $done = $true
                break
            }
        }
        if (-not $done) {
            $idx = [Array]::IndexOf($lines, ($lines | Where-Object { $_ -match '^\s*\[ToolPath\]' } | Select-Object -First 1))
            if ($idx -ge 0) { $lines = $lines[0..$idx] + @("magickExePath=$ExePath") + $lines[($idx + 1)..($lines.Count - 1)] }
            else { $lines = @('[ToolPath]', "magickExePath=$ExePath") + $lines }
        }
        Set-Content -Path $IniPath -Value $lines -Encoding UTF8
    }
    catch {
        Write-Host "  （写入 config.ini 失败：$($_.Exception.Message)，本次仍继续使用）" -ForegroundColor DarkGray
    }
}

$magick = Resolve-Magick $magickCfg
if (-not $magick) {
    Write-Host '[错误] 未找到 ImageMagick (magick.exe)，无法继续。' -ForegroundColor Red
    Write-Host '       请在 config.ini 的 [ToolPath] magickExePath 填写完整路径后重试。' -ForegroundColor Yellow
    Pause-IfInteractive
    exit 1
}
Write-Host "ImageMagick : $magick" -ForegroundColor DarkGray

# ==================== 方向选择（倒计时）====================
$orient = $orientCfg.ToLower()

if ($interactive -and (Test-InteractiveConsole)) {
    Write-Host ''
    Write-Host '===== 页面方向：1=竖版 Portrait  2=横版 Landscape  3=按图片比例自动 =====' -ForegroundColor Cyan
    Write-Host "     ${timeoutSec} 秒内无输入则自动使用默认选项 ${defaultSel}"
    $sel = $null
    for ($t = $timeoutSec; $t -ge 0; $t--) {
        Write-Host "`r剩余 $t 秒，请输入 1 / 2 / 3 ：" -NoNewline
        if ([Console]::KeyAvailable) {
            $sel = ([Console]::ReadKey($true)).KeyChar.ToString()
            break
        }
        Start-Sleep -Milliseconds 1000
    }
    Write-Host ''
    if (-not $sel) { $sel = "$defaultSel"; Write-Host "超时，使用默认选项 $sel" -ForegroundColor DarkGray }
    switch ($sel) {
        '1' { $orient = 'portrait' }
        '2' { $orient = 'landscape' }
        '3' { $orient = 'auto' }
        default { Write-Host "  无效输入 '$sel'，按自动处理" -ForegroundColor Yellow; $orient = 'auto' }
    }
}
elseif ($interactive) {
    Write-Host '  （非交互环境，跳过方向选择，使用 config.ini 的 orientation）' -ForegroundColor DarkGray
}
Write-Host "纸张 = $($paperKey.ToUpper())，方向 = $orient，DPI = $dpi，页边距 = ${marginMm} mm，重叠 = $overlap px" -ForegroundColor Green

# ==================== 收集图片 ====================
$imgList = @(Get-ChildItem -File | Where-Object { $imgExts -contains $_.Extension.ToLower() })
if ($imgList.Count -eq 0) {
    Write-Host "[提示] 当前目录没有可处理的图片，请把长截图放到 $(Get-Location) 后重试。" -ForegroundColor Yellow
    Pause-IfInteractive
    exit 1
}

$outDir = if ($outDirCfg) { Join-Path $scriptDir $outDirCfg } else { $scriptDir }
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory $outDir | Out-Null }

$tmpDir = Join-Path $scriptDir 'tmp_split'
if (Test-Path $tmpDir) { Remove-Item $tmpDir -Recurse -Force }
New-Item -ItemType Directory $tmpDir | Out-Null

# ==================== 主流程 ====================
$idxOf = 0
foreach ($img in $imgList) {
    $idxOf++
    Write-Host ''
    Write-Host "[$idxOf/$($imgList.Count)] 处理：$($img.Name)" -ForegroundColor Cyan

    # 读取尺寸（只取第一帧，兼容多页 tif）
    $wh = & $magick identify -format '%w %h' "$($img.FullName)[0]"
    $p = $wh -split ' '
    $srcW = [int]$p[0]; $srcH = [int]$p[1]
    if ($srcW -le 0 -or $srcH -le 0) { Write-Host '  [跳过] 无法读取图片尺寸' -ForegroundColor Red; continue }
    Write-Host "  原图尺寸 : ${srcW}x${srcH}"

    # auto 方向：按内容宽高比判断（长截图一般宽 < 高 -> 竖版）
    $orientNow = $orient
    if ($orient -eq 'auto') {
        $orientNow = if ($srcH -ge $srcW) { 'portrait' } else { 'landscape' }
    }
    $pg = Get-PagePx -Paper $paperKey -Orient $orientNow -Dpi $dpi -MarginMm $marginMm

    # ASCII 安全的临时文件名，避免中文/特殊字符在不同机器上的编码问题
    $stem = ($img.BaseName -replace '[^A-Za-z0-9]', '')
    if (-not $stem) { $stem = 'img' + $idxOf }

    # 等比例缩放到“内容宽度”，并统一 density 单位（关键）
    $resized = Join-Path $tmpDir ($stem + '_full.png')
    & $magick "$($img.FullName)[0]" -auto-orient `
        -set units PixelsPerInch -set density $dpi `
        -resize ($pg.ContentW.ToString() + 'x') `
        -set units PixelsPerInch -set density $dpi `
        $resized

    $wh2 = & $magick identify -format '%w %h' $resized
    $rw = [int](($wh2 -split ' ')[0])
    $rh = [int](($wh2 -split ' ')[1])
    Write-Host "  缩放后   : ${rw}x${rh}  （页面 $($pg.PageW)x$($pg.PageH) px，内容 $($pg.ContentW)x$($pg.ContentH) px，方向 $orientNow）"

    $tiles = @()
    $y = 0
    $idx = 0
    while ($y -lt $rh) {
        $cropH = $pg.ContentH
        if ($y + $pg.ContentH -gt $rh) { $cropH = $rh - $y }
        if ($cropH -le 0) { break }

        $ext = if ($useJpeg) { 'jpg' } else { 'png' }
        $tile = Join-Path $tmpDir ($stem + '_p' + $idx + '.' + $ext)

        # 画布尺寸：需要补白时用整页，否则用“内容高 + 上下边距”
        $canvasH = if ($cropH -lt $pg.ContentH -and -not $padLastPage) { $cropH + 2 * $pg.MarginPx } else { $pg.PageH }

        # 白色画布 + 贴图（-composite 保证页面尺寸精确，同时天然处理末页补白）
        $enc = @()
        if ($useJpeg) { $enc = @('-quality', $jpegQuality, '-sampling-factor', '4:4:4') }

        & $magick -size ($pg.PageW.ToString() + 'x' + $canvasH.ToString()) xc:white `
            '(' $resized -crop ($pg.ContentW.ToString() + 'x' + $cropH.ToString() + '+0+' + $y) +repage ')' `
            -geometry ('+' + $pg.MarginPx + '+' + $pg.MarginPx) -composite `
            -set units PixelsPerInch -set density $dpi `
            $enc $tile

        $tiles += $tile
        $idx++
        $y += $pg.ContentH - $overlap
    }

    if ($tiles.Count -eq 0) { Write-Host '  [跳过] 没有生成任何分页' -ForegroundColor Red; continue }

    $outPdf = Join-Path $outDir ($img.BaseName + '.pdf')
    & $magick $tiles -set units PixelsPerInch -set density $dpi $outPdf

    # ---------- 校验 ----------
    # 没有安装 Ghostscript 时 magick identify 只会报告 PDF 第一页，
    # 所以这里直接解析 PDF 内部的 /MediaBox（单位 pt）和 /Type /Page 数量。
    $text = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($outPdf))

    $pageCount = ([regex]::Matches($text, '/Type\s*/Page[^s]')).Count
    if ($pageCount -eq 0) { $pageCount = $tiles.Count }

    $boxes = @([regex]::Matches($text, '/MediaBox\s*\[\s*[\d.]+\s+[\d.]+\s+([\d.]+)\s+([\d.]+)\s*\]') |
                ForEach-Object { , @([double]$_.Groups[1].Value, [double]$_.Groups[2].Value) })
    if ($boxes.Count -eq 0) {
        $one = & $magick identify -format '%w %h' "$outPdf[0]"
        $boxes = @(, @([double](($one -split ' ')[0]), [double](($one -split ' ')[1])))
    }

    $mmList = @($boxes | ForEach-Object { , @([math]::Round($_[0] * 25.4 / 72, 1), [math]::Round($_[1] * 25.4 / 72, 1)) })
    $uniq   = @($mmList | ForEach-Object { "$($_[0])x$($_[1])" } | Sort-Object -Unique)
    $sizeMb = [math]::Round((Get-Item $outPdf).Length / 1MB, 2)

    Write-Host "  输出     : $outPdf" -ForegroundColor Green
    Write-Host ("  页数     : {0}   页面尺寸 : {1} mm   文件大小 : {2} MB" -f $pageCount, ($uniq -join ', '), $sizeMb) -ForegroundColor Green

    # 判定：宽度必须等于纸张宽；高度不得超过纸张高（padLastPage=false 时末页允许更短）
    $bad = $false
    foreach ($m in $mmList) {
        if ([math]::Abs($m[0] - $pg.PaperWmm) -gt 1.5) { $bad = $true }
        if ($m[1] -gt ($pg.PaperHmm + 1.5)) { $bad = $true }
        if ($padLastPage -and [math]::Abs($m[1] - $pg.PaperHmm) -gt 1.5) { $bad = $true }
    }
    if ($bad) {
        Write-Host "  [警告] 页面尺寸与 ${paperKey}（$($pg.PaperWmm)x$($pg.PaperHmm) mm）不符，请检查 config.ini 的 dpi / marginMm / padLastPage" -ForegroundColor Magenta
    }
}

# ==================== 收尾 ====================
Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
Write-Host ''
Write-Host '全部完成。打印时选择对应纸张、缩放 100%（“实际大小”）即可。' -ForegroundColor Cyan
Pause-IfInteractive
