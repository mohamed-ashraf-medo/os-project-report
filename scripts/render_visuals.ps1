$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Drawing

$Root = (Get-Location).Path
$OutDir = Join-Path $Root "build\outputs"
$AssetDir = Join-Path $Root "build\assets"
New-Item -ItemType Directory -Force -Path $AssetDir | Out-Null

function New-RoundedRectPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $path.AddArc($x, $y, $d, $d, 180, 90)
    $path.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $path.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $path.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return $path
}

function Render-TerminalPng([string]$TxtFile, [string]$OutPng, [string]$WindowTitle) {
    $raw = Get-Content -Path $TxtFile -Raw -Encoding UTF8
    $lines = ($raw -replace "`r`n", "`n").TrimEnd().Split("`n")

    $fontSize = 16
    $font = New-Object System.Drawing.Font("Consolas", $fontSize, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Point)
    $fontBold = New-Object System.Drawing.Font("Consolas", $fontSize, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Point)
    $titleFont = New-Object System.Drawing.Font("Segoe UI", 11.5, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Point)

    # Measure exact monospace width and line height
    $tmpBmp = New-Object System.Drawing.Bitmap(10, 10)
    $tmpG = [System.Drawing.Graphics]::FromImage($tmpBmp)
    $sf = [System.Drawing.StringFormat]::GenericTypographic
    $sf.FormatFlags = $sf.FormatFlags -bor [System.Drawing.StringFormatFlags]::MeasureTrailingSpaces

    $maxLineWidth = 0.0
    foreach ($line in $lines) {
        $sz = $tmpG.MeasureString($line, $fontBold, 10000, $sf)
        if ($sz.Width -gt $maxLineWidth) { $maxLineWidth = $sz.Width }
    }
    $lineHeight = [math]::Ceiling($tmpG.MeasureString("Mg", $font, 1000, $sf).Height * 1.24)
    $tmpG.Dispose()
    $tmpBmp.Dispose()

    $padX = 32
    $padTop = 22
    $padBottom = 26
    $titleBarH = 44

    $width = [math]::Max(1040, [int]([math]::Ceiling($maxLineWidth) + $padX * 2 + 12))
    $height = $titleBarH + $padTop + ($lines.Count * $lineHeight) + $padBottom

    $bmp = New-Object System.Drawing.Bitmap($width, $height)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    # Outer rounded frame
    $bgBrush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#0B172A"))
    $barBrush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#162338"))
    $borderPen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#294163"), 2)

    $outerPath = New-RoundedRectPath 1 1 ($width - 3) ($height - 3) 14
    $g.FillPath($bgBrush, $outerPath)

    # Clip title bar inside top rounded rect
    $g.SetClip($outerPath)
    $g.FillRectangle($barBrush, 0, 0, $width, $titleBarH)
    $sepPen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#233754"), 1)
    $g.DrawLine($sepPen, 0, $titleBarH, $width, $titleBarH)
    $g.ResetClip()
    $g.DrawPath($borderPen, $outerPath)

    # Window traffic-light dots
    $dots = @("#FF5F56", "#FFBD2E", "#27C93F")
    for ($d = 0; $d -lt 3; $d++) {
        $db = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml($dots[$d]))
        $g.FillEllipse($db, 18 + ($d * 22), 15, 13, 13)
        $db.Dispose()
    }

    # Window title centered
    $titleBrush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#CBD5E1"))
    $tSize = $g.MeasureString($WindowTitle, $titleFont)
    $g.DrawString($WindowTitle, $titleFont, $titleBrush, ($width - $tSize.Width) / 2, ($titleBarH - $tSize.Height) / 2)

    # Text brushes
    $cDefault = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#E2E8F0"))
    $cCyan    = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#38BDF8"))
    $cSky     = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#7DD3FC"))
    $cGreen   = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#4ADE80"))
    $cRed     = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#F87171"))
    $cGold    = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#FACC15"))
    $cMuted   = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#94A3B8"))

    $y = $titleBarH + $padTop
    foreach ($line in $lines) {
        $brush = $cDefault
        $useFont = $font

        if ($line -match '^PS ') {
            $brush = $cCyan; $useFont = $fontBold
        } elseif ($line -match '=====' -or $line -match 'CPU SCHEDULING SIMULATOR' -or $line -match '^---------------') {
            $brush = $cCyan; $useFont = $fontBold
        } elseif ($line -match 'NOT in a safe state|No complete safe sequence|Not enough space|Not allocated') {
            $brush = $cRed; $useFont = $fontBold
        } elseif ($line -match 'Average Waiting Time|Average Turnaround Time|SAFE STATE|Safe Sequence:|successfully\.|Allocated$') {
            $brush = $cGreen; $useFont = $fontBold
        } elseif ($line -match '^\+[-+]+\+$' -or $line -match '^\|.*\|$') {
            $brush = $cSky; $useFont = $fontBold
        } elseif ($line -match '^Process\s+AT\s+BT|^Process\s+Arrival|^Request\s+Memory Needed|^Need Matrix:|^Allocation Matrix|^Remaining space') {
            $brush = $cGold; $useFont = $fontBold
        } elseif ($line -match '^Enter ') {
            $brush = $cMuted
        }

        $g.DrawString($line, $useFont, $brush, $padX, $y, $sf)
        $y += $lineHeight
    }

    $bmp.Save($OutPng, [System.Drawing.Imaging.ImageFormat]::Png)

    $g.Dispose(); $bmp.Dispose()
    $font.Dispose(); $fontBold.Dispose(); $titleFont.Dispose()
    $bgBrush.Dispose(); $barBrush.Dispose(); $borderPen.Dispose(); $sepPen.Dispose(); $titleBrush.Dispose()
    $cDefault.Dispose(); $cCyan.Dispose(); $cSky.Dispose(); $cGreen.Dispose(); $cRed.Dispose(); $cGold.Dispose(); $cMuted.Dispose()
    $outerPath.Dispose()
}

Write-Host "[1/2] Rendering 13 high-DPI terminal screenshots..."
$items = @(
    @{ in = "01_main_menu.txt";      out = "term_01_menu.png";          title = "os_simulator.exe — Main Menu" },
    @{ in = "02_process_mgmt.txt";   out = "term_02_process_mgmt.png";  title = "os_simulator.exe — Process Management (Add / Display / Delete)" },
    @{ in = "03_fcfs.txt";           out = "term_03_fcfs.png";          title = "os_simulator.exe — FCFS Scheduling" },
    @{ in = "04_sjf.txt";            out = "term_04_sjf.png";           title = "os_simulator.exe — SJF (Non-Preemptive) Scheduling" },
    @{ in = "05_srtf.txt";           out = "term_05_srtf.png";          title = "os_simulator.exe — SRTF (Preemptive) Scheduling" },
    @{ in = "06_priority_np.txt";    out = "term_06_priority_np.png";   title = "os_simulator.exe — Priority Non-Preemptive Scheduling" },
    @{ in = "07_priority_p.txt";     out = "term_07_priority_p.png";    title = "os_simulator.exe — Priority Preemptive Scheduling" },
    @{ in = "08_rr.txt";             out = "term_08_rr.png";            title = "os_simulator.exe — Round Robin Scheduling (Q = 3)" },
    @{ in = "09_mem_first_fit.txt";  out = "term_09_mem_first_fit.png"; title = "os_simulator.exe — Memory Allocation (First Fit)" },
    @{ in = "10_mem_best_fit.txt";   out = "term_10_mem_best_fit.png";  title = "os_simulator.exe — Memory Allocation (Best Fit)" },
    @{ in = "11_mem_worst_fit.txt";  out = "term_11_mem_worst_fit.png"; title = "os_simulator.exe — Memory Allocation (Worst Fit)" },
    @{ in = "12_banker_safe.txt";    out = "term_12_banker_safe.png";   title = "os_simulator.exe — Banker's Algorithm (Safe State)" },
    @{ in = "13_banker_unsafe.txt";  out = "term_13_banker_unsafe.png"; title = "os_simulator.exe — Banker's Algorithm (Unsafe State)" }
)

foreach ($it in $items) {
    Render-TerminalPng (Join-Path $OutDir $it.in) (Join-Path $AssetDir $it.out) $it.title
}

Write-Host "[2/2] Rendering scheduling performance comparison chart..."
$metrics = Get-Content (Join-Path $OutDir "metrics.json") -Raw -Encoding UTF8 | ConvertFrom-Json

$chartW = 1280
$chartH = 640
$cbmp = New-Object System.Drawing.Bitmap($chartW, $chartH)
$cg = [System.Drawing.Graphics]::FromImage($cbmp)
$cg.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$cg.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
$cg.Clear([System.Drawing.Color]::White)

# Card border
$cardPath = New-RoundedRectPath 2 2 ($chartW - 5) ($chartH - 5) 14
$cardBorder = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#CBD5E1"), 2)
$cg.DrawPath($cardBorder, $cardPath)

$fTitle  = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
$fSub    = New-Object System.Drawing.Font("Segoe UI", 11.5, [System.Drawing.FontStyle]::Regular)
$fAxis   = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
$fVal    = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
$fLegend = New-Object System.Drawing.Font("Segoe UI", 11.5, [System.Drawing.FontStyle]::Bold)

$bNavy  = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#003757"))
$bCyan  = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#45B0E1"))
$bSlate = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#334155"))
$bMuted = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#64748B"))

$cg.DrawString("CPU Scheduling Algorithms — Performance Comparison", $fTitle, $bNavy, 36, 24)
$cg.DrawString("Average Waiting Time (WT) vs. Average Turnaround Time (TAT) on Unified 4-Process Benchmark", $fSub, $bMuted, 36, 58)

# Legend
$cg.FillRectangle($bNavy, 830, 32, 20, 16)
$cg.DrawString("Avg Waiting Time", $fLegend, $bNavy, 858, 29)
$cg.FillRectangle($bCyan, 1045, 32, 20, 16)
$cg.DrawString("Avg Turnaround Time", $fLegend, $bSlate, 1073, 29)

$plotX = 88
$plotY = 115
$plotW = $chartW - 130
$plotH = 425

$algoOrder = @(
    @{ key = "FCFS";                    label = "FCFS" },
    @{ key = "SJF";                     label = "SJF`n(Non-Pre)" },
    @{ key = "SRTF";                    label = "SRTF`n(Preemptive)" },
    @{ key = "Priority Non-Preemptive"; label = "Priority`n(Non-Pre)" },
    @{ key = "Priority Preemptive";     label = "Priority`n(Preemptive)" },
    @{ key = "Round Robin";             label = "Round Robin`n(Q = 3)" }
)

$maxVal = 0.0
foreach ($ao in $algoOrder) {
    $m = $metrics.scheduling.($ao.key)
    if ($m.avgTAT -gt $maxVal) { $maxVal = $m.avgTAT }
}
$yMax = [math]::Ceiling(($maxVal + 1.5) / 2.0) * 2.0

$gridPen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#E2E8F0"), 1.5)
$axisPen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#64748B"), 2)

# Gridlines
$steps = [int]($yMax / 2)
for ($i = 0; $i -le $steps; $i++) {
    $val = ($yMax / $steps) * $i
    $gy = $plotY + $plotH - ($plotH * ($val / $yMax))
    $cg.DrawLine($gridPen, $plotX, $gy, $plotX + $plotW, $gy)
    $lbl = "{0:N0}" -f $val
    $sz = $cg.MeasureString($lbl, $fSub)
    $cg.DrawString($lbl, $fSub, $bMuted, $plotX - $sz.Width - 10, $gy - ($sz.Height / 2))
}
$cg.DrawLine($axisPen, $plotX, $plotY + $plotH, $plotX + $plotW, $plotY + $plotH)
$cg.DrawLine($axisPen, $plotX, $plotY, $plotX, $plotY + $plotH)

# Bars
$groupW = $plotW / $algoOrder.Count
$barW = 54
$gap = 12
$centerSF = New-Object System.Drawing.StringFormat
$centerSF.Alignment = [System.Drawing.StringAlignment]::Center

for ($i = 0; $i -lt $algoOrder.Count; $i++) {
    $ao = $algoOrder[$i]
    $m = $metrics.scheduling.($ao.key)
    $cx = $plotX + ($i * $groupW) + ($groupW / 2)

    $wtH  = ($m.avgWT  / $yMax) * $plotH
    $tatH = ($m.avgTAT / $yMax) * $plotH

    $x1 = $cx - $barW - ($gap / 2)
    $y1 = $plotY + $plotH - $wtH
    $cg.FillRectangle($bNavy, $x1, $y1, $barW, $wtH)
    $wtStr = "{0:N2}" -f $m.avgWT
    $cg.DrawString($wtStr, $fVal, $bNavy, ($x1 + $barW / 2), $y1 - 24, $centerSF)

    $x2 = $cx + ($gap / 2)
    $y2 = $plotY + $plotH - $tatH
    $cg.FillRectangle($bCyan, $x2, $y2, $barW, $tatH)
    $tatStr = "{0:N2}" -f $m.avgTAT
    $cg.DrawString($tatStr, $fVal, $bSlate, ($x2 + $barW / 2), $y2 - 24, $centerSF)

    $cg.DrawString($ao.label, $fAxis, $bSlate, $cx, $plotY + $plotH + 14, $centerSF)
}

$cbmp.Save((Join-Path $AssetDir "chart_scheduling_comparison.png"), [System.Drawing.Imaging.ImageFormat]::Png)

$cg.Dispose(); $cbmp.Dispose()
$cardPath.Dispose(); $cardBorder.Dispose()
$fTitle.Dispose(); $fSub.Dispose(); $fAxis.Dispose(); $fVal.Dispose(); $fLegend.Dispose()
$bNavy.Dispose(); $bCyan.Dispose(); $bSlate.Dispose(); $bMuted.Dispose()
$gridPen.Dispose(); $axisPen.Dispose(); $centerSF.Dispose()

Write-Host "Done! Rendered 13 terminal screenshots + 1 comparison chart."
