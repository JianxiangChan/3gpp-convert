param(
    [Parameter(Mandatory=$true)][string]$Path,
    [int]$PagesPerChunk = 50,
    [string]$OutDir,
    [switch]$KeepTables          # never split a table across chunks (can shift page counts a lot)
)
$ErrorActionPreference = 'Stop'

$src  = (Resolve-Path $Path).Path
$base = [System.IO.Path]::GetFileNameWithoutExtension($src)
if (-not $OutDir) { $OutDir = Join-Path (Split-Path $src) ($base + '_split' + $PagesPerChunk) }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$tmp     = Join-Path $env:TEMP ('blank_' + [guid]::NewGuid().ToString('N') + '.docx')
$app     = New-Object -ComObject KWps.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try {
    # 1) style/page-setup carrier: a copy of the source with the body removed
    Copy-Item $src $tmp -Force
    $bd = $app.Documents.Open($tmp, $false, $false)
    $bd.Content.Delete()
    $bd.Save()
    $bd.Close($false)

    # 2) page boundaries, snapped to paragraph starts (never inside a table)
    $doc = $app.Documents.Open($src, $false, $true)
    $doc.Repaginate()
    $total = [int]$doc.ComputeStatistics(2)
    Write-Output "source pages = $total"

    $bounds = @(0)
    for ($pg = $PagesPerChunk + 1; $pg -le $total; $pg += $PagesPerChunk) {
        $r    = $doc.GoTo(1, 1, $pg)
        $par  = $r.Paragraphs.Item(1)
        $pos  = [int]$par.Range.Start
        if ($KeepTables -and $par.Range.Information(12)) {   # wdWithInTable
            $pos = [int]$par.Range.Tables.Item(1).Range.Start
        }
        if ($pos -gt $bounds[-1]) { $bounds += $pos }
    }
    $bounds += [int]$doc.Content.End

    # 3) one chunk per range, copied into a fresh style carrier
    for ($i = 0; $i -lt $bounds.Count - 1; $i++) {
        $from = $i * $PagesPerChunk + 1
        $to   = [Math]::Min(($i + 1) * $PagesPerChunk, $total)
        $dst  = Join-Path $OutDir ("{0}_p{1:D4}-{2:D4}.docx" -f $base, $from, $to)

        Copy-Item $tmp $dst -Force
        $nd = $app.Documents.Open($dst, $false, $false)
        $nd.Content.FormattedText = $doc.Range($bounds[$i], $bounds[$i + 1]).FormattedText
        $nd.Repaginate()
        $pages = [int]$nd.ComputeStatistics(2)
        $nd.Save()
        $nd.Close($false)
        Write-Output ("{0}  pages={1}" -f (Split-Path $dst -Leaf), $pages)
    }
} finally {
    $app.Quit()
    if (Test-Path $tmp) { Remove-Item $tmp -Force }
}
