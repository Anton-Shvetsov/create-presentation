# Export a .pptx to PDF (and optionally PNGs) with Microsoft PowerPoint through COM.
# Called by create_presentation/render.py; all paths must be absolute.
#   powershell -NoProfile -ExecutionPolicy Bypass -File render_powerpoint.ps1 `
#       -Pptx C:\deck\presentation.pptx -Pdf C:\deck\presentation.pdf [-PngDir C:\deck\png] [-Width 1467 -Height 825]
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [string]$PngDir = "",
    [int]$Width = 1920,
    [int]$Height = 1080
)
$ErrorActionPreference = 'Stop'
$pp = $null; $pres = $null
try {
    $pp = New-Object -ComObject PowerPoint.Application
    $pp.DisplayAlerts = 1                                        # ppAlertsNone
    $pres = $pp.Presentations.Open($Pptx, $true, $false, $false) # ReadOnly, no window
    $pres.SaveAs($Pdf, 32)                                       # ppSaveAsPDF
    if ($PngDir -ne "") {
        if (-not (Test-Path $PngDir)) { New-Item -ItemType Directory -Path $PngDir | Out-Null }
        $pres.Export($PngDir, "PNG", $Width, $Height)
    }
}
catch {
    Write-Error "PowerPoint export failed: $($_.Exception.Message). Close the file in PowerPoint and retry."
    exit 1
}
finally {
    if ($pres) { try { $pres.Close() } catch {} }
    if ($pp) {
        try { $pp.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
