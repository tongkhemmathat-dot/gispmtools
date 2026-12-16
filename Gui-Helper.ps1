<#
    PMtools - helper for the GUI (PMtoolsGui.exe). Not meant to be run by hand.

    The GUI is a thin C# front end; everything that needs the PMtools engine
    (listing the checks, testing / saving the ArcGIS connection) goes through
    this one script so the GUI never re-implements any engine logic.

    Results are written as UTF-8 JSON to the file given by -Out, not to the
    console, so Thai text never passes through a console code page.
    The password is read from the PM_GUI_PASS environment variable, never from
    the command line.

    ASCII-only: PowerShell 5.1 reads .ps1 as ANSI without a BOM.
#>
param(
    [Parameter(Mandatory)][ValidateSet('List', 'Test', 'Save', 'Clear')][string]$Action,
    [Parameter(Mandatory)][string]$Out,
    [string]$ConfigDir,
    [string]$Url,
    [string]$Username,
    [ValidateSet('Server', 'Portal')][string]$AuthMode = 'Server',
    [string]$PortalUrl = ''
)

$ErrorActionPreference = 'Stop'
$PMRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($PMRoot)) { $PMRoot = $PSScriptRoot }
if ([string]::IsNullOrWhiteSpace($ConfigDir)) { $ConfigDir = Join-Path $PMRoot 'Config' }

. (Join-Path $PMRoot 'Lib\Core.ps1')
. (Join-Path $PMRoot 'Lib\ArcGIS.ps1')
Initialize-PMCore -ConfigDir $ConfigDir

function Write-PMOut {
    param($Object)
    $json = $Object | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText($Out, $json, (New-Object System.Text.UTF8Encoding($false)))
}

try {
    switch ($Action) {
        'List' {
            Clear-PMRegisteredCheck
            foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $PMRoot 'Checks') -Filter '*.ps1' | Sort-Object Name)) {
                . $file.FullName
            }
            $disabled = @(Get-PMSetting -Path 'Checks.Disabled' -Default @())

            $checks = @(Get-PMRegisteredCheck | ForEach-Object {
                $title = Get-PMText -Key $_.TitleKey
                # Plain one-line wording for the GUI list (gui.<ID>); falls back to the report title.
                $gui = Get-PMText -Key ('gui.' + $_.Id)
                if ($gui.Th -like '`[*') { $gui = $title }
                if ($_.Id -like 'AGS*') { $group = 'ArcGIS' } else { $group = 'Server' }
                [pscustomobject]@{
                    Id             = $_.Id
                    TitleTh        = $gui.Th
                    TitleEn        = $gui.En
                    Group          = $group
                    DefaultEnabled = ($disabled -notcontains $_.Id)
                }
            })

            $conn = $null
            $connError = ''
            try {
                $c = Get-PMArcGISConnection
                if ($null -ne $c) {
                    $conn = [pscustomobject]@{ Url = $c.Url; Username = $c.Username; AuthMode = $c.AuthMode; PortalUrl = $c.PortalUrl }
                }
            }
            catch { $connError = $_.Exception.Message }

            Write-PMOut ([pscustomobject]@{
                Version         = [string](Get-PMSetting -Path 'Report.ToolVersion' -Default '')
                IsAdmin         = (Test-PMIsAdministrator)
                Checks          = $checks
                Connection      = $conn
                ConnectionError = $connError
            })
        }

        'Test' {
            $pw = ConvertTo-SecureString -String ([string]$env:PM_GUI_PASS) -AsPlainText -Force
            $r = Test-PMArcGISConnection -Url $Url -Username $Username -Password $pw -AuthMode $AuthMode -PortalUrl $PortalUrl
            Write-PMOut ([pscustomobject]@{ Success = [bool]$r.Success; Message = [string]$r.Message; Version = [string]$r.Version; MachineCount = [int]$r.MachineCount })
        }

        'Save' {
            $pw = ConvertTo-SecureString -String ([string]$env:PM_GUI_PASS) -AsPlainText -Force
            $path = Save-PMArcGISConnection -Url $Url -Username $Username -Password $pw -AuthMode $AuthMode -PortalUrl $PortalUrl
            Write-PMOut ([pscustomobject]@{ Success = $true; Message = [string]$path })
        }

        'Clear' {
            $done = Clear-PMArcGISConnection
            Write-PMOut ([pscustomobject]@{ Success = [bool]$done; Message = '' })
        }
    }
}
catch {
    Write-PMOut ([pscustomobject]@{ Success = $false; Message = $_.Exception.Message; Checks = @() })
    exit 1
}
