<#
    PMtools - government-style report export (Word .docx and/or PDF).

    Reads the PM-Report-<host>_<time>.json that Start-PMCheck.ps1 wrote and
    produces a Thai government-format document (memo cover + attached report)
    next to it:

        .\Export-PMDocxReport.ps1 -DataPath D:\reports\PM-Report-SRV01_20261208-0900.json
        .\Export-PMDocxReport.ps1 -DataPath ...json -Format Pdf -OpenReport
        .\Export-PMDocxReport.ps1 -DataPath ...json -Format Both

    Word installed  -> .docx and .pdf both come from Word (identical layout).
    No Word + Pdf   -> falls back to printing the sibling .html report to PDF
                       through Microsoft Edge/Chrome (HTML layout, not memo).
    No Word + Docx  -> fails: an editable Word file needs Word.

    Header/signer values (agency, doc number, signer...) come from
    Config\settings.json -> GovDoc beside this script, not from the JSON.
    Does not need Administrator rights.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$DataPath,
    [string]$ConfigDir,
    [ValidateSet('Docx', 'Pdf', 'Both')][string]$Format = 'Docx',
    # Default: <json name>.docx / .pdf next to the input JSON.
    [string]$OutputPath,
    [switch]$OpenReport
)

$ErrorActionPreference = 'Stop'

# $PSScriptRoot is empty during param() defaults under `powershell -File`;
# resolve the folder here (see Start-PMCheck.ps1).
$PMRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($PMRoot)) { $PMRoot = $PSScriptRoot }
if ([string]::IsNullOrWhiteSpace($ConfigDir)) { $ConfigDir = Join-Path $PMRoot 'Config' }

if (-not (Test-Path -LiteralPath $DataPath)) { throw "Data file not found: $DataPath" }
$DataPath = (Resolve-Path -LiteralPath $DataPath).Path
$base = if ($OutputPath) { [IO.Path]::ChangeExtension([IO.Path]::GetFullPath($OutputPath), $null).TrimEnd('.') }
        else { [IO.Path]::ChangeExtension($DataPath, $null).TrimEnd('.') }
$docxPath = if ($Format -ne 'Pdf')  { "$base.docx" } else { $null }
$pdfPath  = if ($Format -ne 'Docx') { "$base.pdf" }  else { $null }

. (Join-Path $PMRoot 'Lib\Core.ps1')
. (Join-Path $PMRoot 'Lib\Report.Html.ps1')
. (Join-Path $PMRoot 'Lib\Report.Docx.ps1')
Initialize-PMCore -ConfigDir $ConfigDir

Write-PMLog ''
Write-PMLog 'PMtools - report export' -Level Step
Write-PMLog ("Data   : {0}" -f $DataPath)

# PS 5.1 ConvertFrom-Json turns "/Date(..)/" back into [datetime] itself.
$payload = Get-Content -LiteralPath $DataPath -Raw -Encoding UTF8 | ConvertFrom-Json
if (-not $payload.Meta -or -not $payload.Results) {
    throw "This does not look like a PMtools report .json (missing Meta or Results): $DataPath"
}
$meta = [pscustomobject]@{
    Hostname    = $payload.Meta.Hostname
    GeneratedAt = $payload.Meta.GeneratedAt
    DurationSec = $payload.Meta.DurationSec
    ToolVersion = $payload.Meta.ToolVersion
    IsAdmin     = $payload.Meta.IsAdmin
    Config      = Get-PMConfig
}

$sw = [System.Diagnostics.Stopwatch]::StartNew()
$made = @()
try {
    New-PMDocxReport -Results @($payload.Results) -Meta $meta -Path $docxPath -PdfPath $pdfPath
    $made = @($docxPath, $pdfPath) | Where-Object { $_ }
}
catch {
    $wordErr = $_.Exception.Message
    if (-not $pdfPath -or $wordErr -notmatch 'Word could not be started') {
        Write-PMLog ("Failed: {0}" -f $wordErr) -Level Bad
        throw
    }
    # No Word: PDF from the HTML report via Edge/Chrome instead.
    Write-PMLog (Get-PMText -Key 'gov.wordMissing').En -Level Warn
    $html = [IO.Path]::ChangeExtension($DataPath, '.html')
    if (-not (Test-Path -LiteralPath $html)) { throw "No Word, and no HTML report to fall back on: $html" }
    Export-PMHtmlPdf -HtmlPath $html -PdfPath $pdfPath | Out-Null
    $made = @($pdfPath)
    if ($docxPath) { Write-PMLog 'Word file skipped: Microsoft Word is required for .docx.' -Level Warn }
}
$sw.Stop()

foreach ($m in $made) { Write-PMLog ("Report : {0}" -f $m) -Level Good }
Write-PMLog ("Done in {0:N1} s" -f ($sw.ElapsedMilliseconds / 1000))
Write-PMLog ''

if ($OpenReport -and $made) { Start-Process $made[-1] }
