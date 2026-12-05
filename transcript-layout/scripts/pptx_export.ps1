param(
    [Parameter(Mandatory=$true)][string]$PptxPath,
    [Parameter(Mandatory=$true)][string]$OutputDir,
    [int]$Width = 1920,
    [switch]$IncludeHidden
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $PptxPath)) {
    Write-Error "PPTX not found: $PptxPath"
    exit 1
}

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

# Detect whether PowerPoint is ALREADY running so we NEVER kill user's open decks
$existingPpt = @(Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue)
$wasRunning = ($existingPpt.Count -gt 0)

$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    # ReadOnly=$true, Untitled=$false, WithWindow=$false
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)
    $count = $pres.Slides.Count

    # Compute export height from actual slide aspect ratio instead of hardcoding 16:9
    $sw = [double]$pres.PageSetup.SlideWidth
    $sh = [double]$pres.PageSetup.SlideHeight
    $Height = if ($sw -gt 0 -and $sh -gt 0) { [int][Math]::Round($Width * ($sh / $sw)) } else { 1080 }

    $exported = 0
    $skippedHidden = 0
    for ($i = 1; $i -le $count; $i++) {
        $slide = $pres.Slides.Item($i)
        $isHidden = ($slide.SlideShowTransition.Hidden -eq -1) # msoTrue = -1
        if ($isHidden -and -not $IncludeHidden) {
            $skippedHidden++
            continue
        }
        $exported++
        $num = "{0:D3}" -f $exported
        $outFile = Join-Path $OutputDir "slide_$num.png"
        $slide.Export($outFile, "PNG", $Width, $Height)
    }
    Write-Output "Exported $exported slides (skipped hidden: $skippedHidden, size: ${Width}x${Height}) to $OutputDir"
}
finally {
    if ($pres) {
        try { $pres.Close() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null 2>$null
    }
    if ($ppt) {
        # Only Quit if WE launched PowerPoint and no other presentations are open
        if (-not $wasRunning) {
            try {
                if ($ppt.Presentations.Count -eq 0) {
                    $ppt.Quit()
                }
            } catch {}
        }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null 2>$null
    }
}
