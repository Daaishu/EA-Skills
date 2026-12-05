param(
    [Parameter(Mandatory=$true)][string]$DocxPath,
    [Parameter(Mandatory=$true)][string]$PdfPath
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $DocxPath)) {
    Write-Error "DOCX not found: $DocxPath"
    exit 1
}

$docxAbs = (Resolve-Path $DocxPath).Path
$pdfDir = Split-Path -Parent $PdfPath
if ($pdfDir -and -not (Test-Path $pdfDir)) {
    New-Item -ItemType Directory -Force -Path $pdfDir | Out-Null
}
$pdfAbs = [System.IO.Path]::GetFullPath($PdfPath)

$existingWord = @(Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue)
$wasRunning = ($existingWord.Count -gt 0)

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    # Open read-only without affecting recent files
    $doc = $word.Documents.Open($docxAbs, $false, $true, $false)
    # 17 = wdFormatPDF, CreateBookmarks: 1 = wdExportCreateHeadingBookmarks
    $doc.ExportAsFixedFormat(
        $pdfAbs,
        17,     # wdExportFormatPDF
        $false, # OpenAfterExport
        0,      # wdExportOptimizeForPrint
        0,      # wdExportAllDocument
        1, 1,   # From, To
        0,      # wdExportDocumentContent
        $true,  # IncludeDocProps
        $true,  # KeepIRM
        1       # wdExportCreateHeadingBookmarks
    )
    Write-Output "Exported PDF via Word COM: $pdfAbs"
}
finally {
    if ($doc) {
        try { $doc.Close(0) } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null 2>$null
    }
    if ($word) {
        if (-not $wasRunning) {
            try {
                if ($word.Documents.Count -eq 0) {
                    $word.Quit(0)
                }
            } catch {}
        }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null 2>$null
    }
}
