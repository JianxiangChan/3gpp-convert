<#
.SYNOPSIS
    Export a source document to PDF for visual verification.

.DESCRIPTION
    Tries Microsoft Word first, then WPS.  This order matters: WPS COM's
    ExportAsFixedFormat drops some inline OMML (m:oMath) formulas, leaving
    blank gaps in the PDF, so a visual comparison of OMML formulas against a
    WPS-exported PDF is unreliable.  Word renders OMML faithfully.

    Page layout may differ slightly between Word and WPS; that is harmless
    for visual verification (the crop is re-found by text), but do not use
    the Word PDF for page-count assertions.

.PARAMETER Path
    Source .docx path.

.PARAMETER OutPath
    Destination PDF path.

.PARAMETER Renderer
    auto (default) | word | wps.  auto tries Word then WPS.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File doc2pdf.ps1 `
        -Path "%WORK%\<STEM>.docx" -OutPath "%WORK%\source.pdf"
#>
param(
    [Parameter(Mandatory=$true)][string]$Path,
    [Parameter(Mandatory=$true)][string]$OutPath,
    [ValidateSet('auto','word','wps')][string]$Renderer = 'auto'
)
$ErrorActionPreference = 'Stop'
$Path = (Resolve-Path $Path).Path
$OutPath = [System.IO.Path]::GetFullPath($OutPath)
$outDir = Split-Path -Parent $OutPath
if ($outDir -and -not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}
$pdfFormat = 17   # wdExportFormatPDF / WPS equivalent

function Test-Word {
    try {
        $w = New-Object -ComObject Word.Application
        $null = $w.Version
        $w.Quit()
        return $true
    } catch {
        return $false
    }
}

if ($Renderer -in @('auto','word')) {
    $wordOk = if ($Renderer -eq 'word') { $true } else { Test-Word }
    if ($wordOk) {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false
        $app.DisplayAlerts = 0
        try {
            $doc = $app.Documents.Open($Path, $false, $true)
            $doc.ExportAsFixedFormat($OutPath, $pdfFormat)
            $doc.Close($false)
        } finally {
            $app.Quit()
        }
        if (-not (Test-Path $OutPath)) {
            throw "Word did not produce $OutPath"
        }
        Write-Output ("PDF={0}`nRENDERER=word" -f $OutPath)
        exit 0
    }
    if ($Renderer -eq 'word') {
        throw "Microsoft Word COM is not available"
    }
}

# WPS fallback
$app = New-Object -ComObject KWps.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try {
    $doc = $app.Documents.Open($Path, $false, $true)
    $doc.ExportAsFixedFormat($OutPath, $pdfFormat)
    $doc.Close($false)
} finally {
    $app.Quit()
}
if (-not (Test-Path $OutPath)) {
    throw "WPS did not produce $OutPath"
}
Write-Output ("PDF={0}`nRENDERER=wps`nWARNING=WPS PDF may drop inline OMML formulas; mark OMML visual checks uncertain" -f $OutPath)
