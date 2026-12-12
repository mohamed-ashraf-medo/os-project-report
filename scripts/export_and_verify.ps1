$ErrorActionPreference = "Stop"

$Root = (Get-Location).Path
$PptxPath = Join-Path $Root "OS_Project_Report.pptx"
$PdfPath  = Join-Path $Root "OS_Project_Report.pdf"
$PreviewDir = Join-Path $Root "build\previews"

if (-not (Test-Path $PptxPath)) { throw "PPTX not found at $PptxPath" }
if (Test-Path $PreviewDir) { Remove-Item -Recurse -Force $PreviewDir }
New-Item -ItemType Directory -Force -Path $PreviewDir | Out-Null

Write-Host "[1/2] Launching Microsoft PowerPoint COM to export PDF & slide previews..."
$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)

    # Export PDF (ppSaveAsPDF = 32)
    if (Test-Path $PdfPath) { Remove-Item -Force $PdfPath }
    $pres.SaveAs($PdfPath, 32)
    Write-Host "  Exported PDF: $PdfPath"

    # Export individual high-res slide PNGs (1125 x 1625 px for crisp A4 portrait QA)
    $count = $pres.Slides.Count
    for ($i = 1; $i -le $count; $i++) {
        $slidePng = Join-Path $PreviewDir "Slide$i.PNG"
        $pres.Slides.Item($i).Export($slidePng, "PNG", 1125, 1625)
    }
    Write-Host "[2/2] Exported $count slide previews into $PreviewDir."
} finally {
    if ($pres) {
        try { $pres.Close() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
    }
    if ($ppt) {
        try { $ppt.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
