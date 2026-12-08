<#
    Builds Dist\PMtools-GUI-<version>.exe - the WinForms front end plus the
    PMtools engine embedded as a zip resource.

    Needs nothing but what Windows already ships: the C# compiler inside
    .NET Framework 4 (csc.exe). No SDK, no NuGet, no internet.

        .\Build-PMGui.ps1
#>
[CmdletBinding()]
param([string]$OutDir)

$ErrorActionPreference = 'Stop'
$PMRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($PMRoot)) { $PMRoot = $PSScriptRoot }
if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $PMRoot 'Dist' }
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

$csc = Join-Path $env:windir 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) { $csc = Join-Path $env:windir 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path -LiteralPath $csc)) { throw 'csc.exe (.NET Framework 4) was not found on this machine.' }

$settings = Get-Content -LiteralPath (Join-Path $PMRoot 'Config\settings.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$version  = [string]$settings.Report.ToolVersion

# The GUI replaces the console menu, so Show-PMMenu.ps1 stays out; the
# monitor script stays in for the optional CPU/memory sampling.
$rootFiles = @('Start-PMCheck.ps1', 'Start-PMMonitor.ps1', 'Gui-Helper.ps1', 'Export-PMDocxReport.ps1')
$dirs = @(
    @{ Name = 'Lib';    Filter = '*.ps1' },
    @{ Name = 'Checks'; Filter = '*.ps1' },
    @{ Name = 'Config'; Filter = '*.json' }
)
$exclude = @()

$stage = Join-Path ([IO.Path]::GetTempPath()) ('PMgui-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$zip   = "$stage.zip"
New-Item -ItemType Directory -Path $stage -Force | Out-Null
try {
    foreach ($f in $rootFiles) { Copy-Item -LiteralPath (Join-Path $PMRoot $f) -Destination $stage -Force }
    foreach ($d in $dirs) {
        $dest = Join-Path $stage $d.Name
        New-Item -ItemType Directory -Path $dest -Force | Out-Null
        Get-ChildItem -LiteralPath (Join-Path $PMRoot $d.Name) -Filter $d.Filter -File |
            Where-Object { $exclude -notcontains $_.Name } |
            ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $dest -Force }
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
    [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)

    $exe = Join-Path $OutDir ("PMtools-GUI-{0}.exe" -f $version)
    if (Test-Path -LiteralPath $exe) { Remove-Item -LiteralPath $exe -Force }

    $refs = @('System.dll', 'System.Core.dll', 'System.Drawing.dll', 'System.Windows.Forms.dll',
              'System.Web.Extensions.dll', 'System.IO.Compression.dll', 'System.IO.Compression.FileSystem.dll')
    $cscArgs = @('/nologo', '/target:winexe', '/optimize+', '/codepage:65001', "/out:$exe",
                 "/win32manifest:$(Join-Path $PMRoot 'Gui\app.manifest')",
                 "/resource:$zip,payload.zip")
    foreach ($r in $refs) { $cscArgs += "/reference:$r" }
    $cscArgs += (Join-Path $PMRoot 'Gui\PMtoolsGui.cs')

    & $csc @cscArgs
    if ($LASTEXITCODE -ne 0) { throw "csc.exe failed (exit $LASTEXITCODE)." }
}
finally {
    Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host 'Built:' -ForegroundColor Green
Write-Host ("  {0}  ({1:N0} KB)" -f $exe, ((Get-Item -LiteralPath $exe).Length / 1KB))
