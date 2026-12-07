<#
.SYNOPSIS
    Convert .doc -> .docx via WPS COM and record page count.
.PARAMETER Path
    Source .doc path.
.PARAMETER OutPath
    Destination .docx path (default: same base name, .docx).
#>
param(
    [Parameter(Mandatory=$true)][string]$Path,
    [string]$OutPath
)
$ErrorActionPreference = 'Stop'
$Path = (Resolve-Path $Path).Path
if (-not $OutPath) {
    $OutPath = [System.IO.Path]::ChangeExtension($Path, '.docx')
}
$app = New-Object -ComObject KWps.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try {
    $doc = $app.Documents.Open($Path, $false, $false)
    $doc.SaveAs2($OutPath, 12)   # 12 = wdFormatXMLDocument
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)   # 2 = wdStatisticPages
    $doc.Close($false)
} finally {
    $app.Quit()
}
Write-Output ("DOCX={0}`nPAGES={1}" -f $OutPath, $pages)
