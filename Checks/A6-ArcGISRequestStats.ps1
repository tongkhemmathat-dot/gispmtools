# PMtools check - ArcGIS Server per-service request totals by month, read from
# the site's own usage statistics files (*.dat-u). ASCII-only; text comes from
# i18n.json.
#
# LOCAL-ONLY. Unlike every other A*-ArcGIS* check this one does not talk to
# the site over HTTPS for its data - it reads files straight off the disk of
# the ArcGIS Server machine, so it only makes sense when the PMtools .cmd is
# sitting on that same machine. It is therefore:
#   - disabled by default (Checks.Disabled), and
#   - NOT part of a plain "-Group ArcGIS" run (Start-PMCheck.ps1 drops it
#     unless it is named with -Only), and
#   - given its own menu entry that is offered for this machine only.
# On a machine that is not an ArcGIS Server node the check returns an INFO
# card explaining that, never an error.
#
# Where the files are: <arcgissystem directory>\statistics, e.g.
# D:\arcgisserver\directories\arcgissystem\statistics. The arcgissystem
# directory is read from the site's own configuration (Admin API
# /system/directories) so a relocated install is followed; the optional
# setting ArcGIS.StatisticsPath overrides it (also the way to point at a copy
# of the logs brought from another machine, UNC paths included).
#
# Format (checked against a real 13-column sample, ArcGIS Server 11.5):
#   <epoch ms UTC>,<Folder/Name.Type>,<requests>,<busy>,<errors>,<timeouts>,
#   <completed>,<max response s>,<total response s>,<...4 more, unused here>
# Files are read by column POSITION, so older 9-column files and newer
# 13-column files can sit in the same folder. Only *.dat-u is read:
# .dat-i (instance stats), .dat-uu (per-user, uncommitted) and .dat-l
# (lifecycle) would inflate or distort the counts.
#
# Month boundaries use the machine's local time zone (settings
# ArcGIS.RequestStatsUtcOffsetHours forces a fixed offset instead).
# Service names are matched case-insensitively - ArcGIS treats Forest_Report
# and Forest_report as one service, and the sample logs contain both spellings.

function Get-PMArcGISStatisticsPath {
    # Returns [pscustomobject]@{ Path; Source; Error }.
    # PM_STATISTICS_PATH is how the GUI hands over the folder the operator picked
    # (it cannot answer the console prompt below). It wins over settings.json.
    $envPath = [string]$env:PM_STATISTICS_PATH
    if (-not [string]::IsNullOrWhiteSpace($envPath)) {
        return [pscustomobject]@{ Path = $envPath.Trim(); Source = 'gui'; Error = '' }
    }

    $override = [string](Get-PMSetting -Path 'ArcGIS.StatisticsPath' -Default '')
    if (-not [string]::IsNullOrWhiteSpace($override)) {
        return [pscustomobject]@{ Path = $override.Trim(); Source = 'settings'; Error = '' }
    }

    try {
        $session = Get-PMArcGISSession
        $resp    = Invoke-PMArcGISAdmin -Root $session.Root -Path 'system/directories' -Token $session.Token -TimeoutSec $session.TimeoutSec
        $dirs    = @($resp.directories)
        $sys     = $dirs | Where-Object { [string]$_.name -eq 'arcgissystem' } | Select-Object -First 1
        if (-not $sys) { $sys = $dirs | Where-Object { [string]$_.directoryType -eq 'SYSTEM' } | Select-Object -First 1 }
        if (-not $sys -or [string]::IsNullOrWhiteSpace([string]$sys.physicalPath)) {
            return [pscustomobject]@{ Path = ''; Source = 'api'; Error = 'the site configuration has no arcgissystem directory' }
        }
        return [pscustomobject]@{ Path = (Join-Path ([string]$sys.physicalPath) 'statistics'); Source = 'api'; Error = '' }
    }
    catch {
        return [pscustomobject]@{ Path = ''; Source = 'api'; Error = $_.Exception.Message }
    }
}

function Read-PMArcGISStatFile {
    # Folds one .dat-u file into $Acc (hashtable keyed "service|yyyy-MM").
    # Returns the number of data rows used.
    param(
        [string]$Path,
        [hashtable]$Acc,
        [hashtable]$Names,        # lower-case path -> display name (most frequent spelling kept by caller)
        [hashtable]$MonthCache,   # epoch ms -> yyyy-MM-dd (local day)
        [hashtable]$DayTotals,    # yyyy-MM-dd -> requests, all services
        $FixedOffset
    )
    $used = 0
    $sr = New-Object System.IO.StreamReader($Path, [System.Text.Encoding]::UTF8, $true)
    try {
        while ($null -ne ($line = $sr.ReadLine())) {
            if ($line.Length -lt 5) { continue }
            $f = $line.Split(',')
            if ($f.Count -lt 3) { continue }

            $svc = $f[1].Trim()
            if ($svc.Length -eq 0) { continue }

            $ms = 0.0; $req = 0.0
            if (-not [double]::TryParse($f[0], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$ms)) { continue }
            if (-not [double]::TryParse($f[2], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$req)) { continue }

            $month = $MonthCache[$ms]   # holds the day string
            if ($null -eq $month) {
                $dto = [DateTimeOffset]::FromUnixTimeMilliseconds([int64]$ms)
                if ($null -ne $FixedOffset) { $day = $dto.ToOffset($FixedOffset).ToString('yyyy-MM-dd') }
                else                        { $day = $dto.ToLocalTime().ToString('yyyy-MM-dd') }
                $MonthCache[$ms] = $day
                $month = $day
            }
            $day   = $month
            $month = $day.Substring(0, 7)
            $DayTotals[$day] = [double]$DayTotals[$day] + $req

            $err = 0.0; $tmo = 0.0; $mx = 0.0; $tot = 0.0
            if ($f.Count -ge 9) {
                $n = 0.0
                $ci = [System.Globalization.CultureInfo]::InvariantCulture
                $st = [System.Globalization.NumberStyles]::Float
                if ([double]::TryParse($f[4], $st, $ci, [ref]$n)) { $err = $n }
                if ([double]::TryParse($f[5], $st, $ci, [ref]$n)) { $tmo = $n }
                if ([double]::TryParse($f[7], $st, $ci, [ref]$n)) { $mx  = $n }
                if ([double]::TryParse($f[8], $st, $ci, [ref]$n)) { $tot = $n }
            }

            $lower = $svc.ToLowerInvariant()
            # Inner table must be case-SENSITIVE (PowerShell's @{} is not) so the
            # Forest_Report / Forest_report spellings are counted separately and
            # the more frequent one can be chosen as the display name.
            $spell = $Names[$lower]
            if ($null -eq $spell) {
                $spell = New-Object System.Collections.Hashtable ([StringComparer]::Ordinal)
                $Names[$lower] = $spell
            }
            $spell[$svc] = 1 + [int]$spell[$svc]

            $key = "$lower|$month"
            $a = $Acc[$key]
            if ($null -eq $a) {
                $a = @{ Req = 0.0; Err = 0.0; Tmo = 0.0; Max = 0.0; Tot = 0.0 }
                $Acc[$key] = $a
            }
            $a.Req += $req; $a.Err += $err; $a.Tmo += $tmo; $a.Tot += $tot
            if ($mx -gt $a.Max) { $a.Max = $mx }
            $used++
        }
    }
    finally { $sr.Dispose() }
    return $used
}

function Read-PMStatisticsPathManual {
    # Last resort when the folder could not be found on its own: ask the
    # operator to type it, for THIS run only (nothing is written to
    # settings.json). Returns '' when there is no console to ask on, or the
    # operator cancels with a blank line.
    param([string]$Reason)

    try { if ([Console]::IsInputRedirected) { return '' } } catch { return '' }

    Write-Host ''
    Write-Host ('  Statistics folder not found: {0}' -f $Reason) -ForegroundColor Yellow
    Write-Host '  Type the full path of the folder that holds the *.dat-u files, for example' -ForegroundColor DarkGray
    Write-Host '    D:\arcgisserver\directories\arcgissystem\statistics' -ForegroundColor DarkGray
    Write-Host '  (used for this run only; leave blank to cancel)' -ForegroundColor DarkGray

    while ($true) {
        $typed = Read-Host '  Statistics folder'
        if ([string]::IsNullOrWhiteSpace($typed)) { return '' }
        $typed = $typed.Trim().Trim('"')
        if (Test-Path -LiteralPath $typed -PathType Container) { return $typed }
        Write-Host ('  Folder not found: {0}' -f $typed) -ForegroundColor Yellow
    }
}

function Invoke-PMCheckArcGISRequestStats {

    try {
        try {
            $loc = Get-PMArcGISStatisticsPath
        }
        finally {
            Restore-PMArcGISCertificatePolicy
        }

        # Not found on its own (no connection / no such folder here): ask for
        # the path by hand instead of making the operator edit settings.json.
        if ([string]::IsNullOrWhiteSpace($loc.Path) -or -not (Test-Path -LiteralPath $loc.Path -PathType Container)) {
            if ([string]::IsNullOrWhiteSpace($loc.Path)) { $why = $loc.Error } else { $why = $loc.Path }
            $manual = Read-PMStatisticsPathManual -Reason $why
            if (-not [string]::IsNullOrWhiteSpace($manual)) {
                $loc = [pscustomobject]@{ Path = $manual; Source = 'manual'; Error = '' }
            }
        }

        if ([string]::IsNullOrWhiteSpace($loc.Path)) {
            return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'WARN' `
                -SummaryKey 'agsreq.summary.nopath' -SummaryValues @($loc.Error) `
                -Findings @(New-PMFinding -Severity 'WARN' -TextKey 'agsreq.finding.nopath' -Values @($loc.Error))
        }

        if (-not (Test-Path -LiteralPath $loc.Path -PathType Container)) {
            return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'INFO' `
                -SummaryKey 'agsreq.summary.notlocal' -SummaryValues @($loc.Path) `
                -Findings @(New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.notlocal' -Values @($loc.Path, $env:COMPUTERNAME))
        }

        $fixedOffset = $null
        $offsetSetting = Get-PMSetting -Path 'ArcGIS.RequestStatsUtcOffsetHours' -Default $null
        if ($null -ne $offsetSetting -and "$offsetSetting" -ne '') {
            $fixedOffset = [TimeSpan]::FromHours([double]$offsetSetting)
        }

        $acc        = @{}
        $names      = @{}
        $monthCache = @{}
        $dayTotals  = @{}
        $nodeFiles  = @{}
        $seenFiles  = @{}
        $dupFiles   = @()
        $badFiles   = @()
        $fileCount  = 0

        $files = @(Get-ChildItem -LiteralPath $loc.Path -Recurse -File -Filter '*.dat-u' -ErrorAction SilentlyContinue |
                   Sort-Object FullName)

        foreach ($file in $files) {
            if ($file.Length -le 0) { continue }

            # The same file name twice (a copied Backup folder, say) would
            # double every count. Keep the first, report the rest.
            $fnKey = $file.Name.ToLowerInvariant()
            if ($seenFiles.ContainsKey($fnKey)) { $dupFiles += $file.FullName; continue }
            $seenFiles[$fnKey] = $true

            try {
                $n = Read-PMArcGISStatFile -Path $file.FullName -Acc $acc -Names $names -MonthCache $monthCache -DayTotals $dayTotals -FixedOffset $fixedOffset
                if ($n -gt 0) {
                    $fileCount++
                    $idx  = $file.Name.IndexOf('-20')
                    if ($idx -gt 0) { $node = $file.Name.Substring(0, $idx) } else { $node = $file.Directory.Name }
                    $nodeFiles[$node] = 1 + [int]$nodeFiles[$node]
                }
            }
            catch { $badFiles += ('{0} ({1})' -f $file.Name, $_.Exception.Message) }
        }

        if ($acc.Count -eq 0) {
            return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'INFO' `
                -SummaryKey 'agsreq.summary.nodata' -SummaryValues @($loc.Path)
        }

        # ---- fold the accumulator into per-service / per-month views ------
        $display = @{}
        foreach ($k in $names.Keys) {
            $display[$k] = ($names[$k].GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Key
        }

        $monthTotals = @{}
        $services    = @{}
        foreach ($key in $acc.Keys) {
            $parts = $key.Split('|')
            $svcKey = $parts[0]; $month = $parts[1]
            $a = $acc[$key]

            $monthTotals[$month] = [double]$monthTotals[$month] + $a.Req

            $s = $services[$svcKey]
            if ($null -eq $s) {
                $s = [pscustomobject]@{ Service = $display[$svcKey]; Req = 0.0; Err = 0.0; Tmo = 0.0; Max = 0.0; Tot = 0.0; Months = @{} }
                $services[$svcKey] = $s
            }
            $s.Req += $a.Req; $s.Err += $a.Err; $s.Tmo += $a.Tmo; $s.Tot += $a.Tot
            if ($a.Max -gt $s.Max) { $s.Max = $a.Max }
            $s.Months[$month] = $a.Req
        }

        $months     = @($monthTotals.Keys | Sort-Object)
        $grandTotal = ($monthTotals.Values | Measure-Object -Sum).Sum
        $svcList    = @($services.Values | Sort-Object Req -Descending)
        $topCount   = [int](Get-PMSetting -Path 'ArcGIS.TopServiceCount' -Default 10)

        # ---- CSV: same layout as the original Total_Request_from_Stat tool
        # (Folder, Service_Name, Service_Type, Full_Path, one column per
        # month named like Nov-2025, Total_Requests, then a GRAND TOTAL row),
        # UTF-8 with BOM so Thai names open correctly in Excel. The file name
        # keeps the Summary_ArcGIS_ prefix that tool skips when it re-reads a
        # folder.
        $csvPath = ''
        try {
            $outRoot = Get-PMOutputRoot
            if ($outRoot) {
                if (-not (Test-Path -LiteralPath $outRoot)) { New-Item -ItemType Directory -Path $outRoot -Force | Out-Null }
                $csvPath = Join-Path $outRoot ("Summary_ArcGIS_Total_Requests_{0}_{1}.csv" -f $env:COMPUTERNAME, (Get-Date).ToString('yyyyMMdd-HHmm'))

                $inv = [System.Globalization.CultureInfo]::InvariantCulture
                $monthHeads = @($months | ForEach-Object { [datetime]::ParseExact($_, 'yyyy-MM', $inv).ToString('MMM-yyyy', $inv) })
                $q = { param($v) $s = [string]$v; if ($s -match '[",\r\n]') { '"' + $s.Replace('"', '""') + '"' } else { $s } }

                $sb = New-Object System.Text.StringBuilder
                $head = @('Folder', 'Service_Name', 'Service_Type', 'Full_Path') + $monthHeads + @('Total_Requests')
                [void]$sb.Append(((@($head) | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")

                $csvSorted = @($svcList | ForEach-Object {
                    $svcName = $_.Service
                    $slash = $svcName.IndexOf('/')
                    if ($slash -ge 0) { $folder = $svcName.Substring(0, $slash); $rest = $svcName.Substring($slash + 1) }
                    else              { $folder = 'Root'; $rest = $svcName }
                    $dot = $rest.LastIndexOf('.')
                    if ($dot -ge 0) { $nm = $rest.Substring(0, $dot); $ty = $rest.Substring($dot + 1) } else { $nm = $rest; $ty = 'Unknown' }
                    [pscustomobject]@{ Folder = $folder; Name = $nm; Type = $ty; Svc = $_ }
                } | Sort-Object Folder, Name)

                foreach ($r in $csvSorted) {
                    $cells = @($r.Folder, $r.Name, $r.Type, $r.Svc.Service)
                    foreach ($m in $months) { $cells += [int64]$r.Svc.Months[$m] }
                    $cells += [int64]$r.Svc.Req
                    [void]$sb.Append((($cells | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")
                }

                $gt = @('GRAND TOTAL', '', '', '')
                foreach ($m in $months) { $gt += [int64]$monthTotals[$m] }
                $gt += [int64]$grandTotal
                [void]$sb.Append((($gt | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")

                [System.IO.File]::WriteAllText($csvPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
            }
        }
        catch { $csvPath = '' }
        # ---- findings ------------------------------------------------------
        $findings = @()
        if ($nodeFiles.Count -gt 0) {
            $nodeText = (($nodeFiles.GetEnumerator() | Sort-Object Name | ForEach-Object { '{0}: {1}' -f $_.Key, $_.Value }) -join '; ')
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.nodes' -Values @($fileCount, $nodeText)
        }
        if ($dupFiles.Count -gt 0) {
            $findings += New-PMFinding -Severity 'WARN' -TextKey 'agsreq.finding.dups' -Values @($dupFiles.Count, (Get-PMShortText -Text ($dupFiles[0]) -MaxLength 120))
        }
        if ($badFiles.Count -gt 0) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.bad' -Values @($badFiles.Count, (Get-PMShortText -Text ($badFiles[0]) -MaxLength 160))
        }
        $curMonth = (Get-Date).ToString('yyyy-MM')
        if ($months -contains $curMonth) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.partial' -Values @($curMonth)
        }
        $timeoutTotal = ($svcList | Measure-Object -Property Tmo -Sum).Sum
        if ($timeoutTotal -gt 0) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.timeouts' -Values @([int64]$timeoutTotal)
        }
        if ($csvPath) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.csv' -Values @($csvPath)
        }

        # ---- table: top N services ----------------------------------------
        $columns = @(
            (New-PMColumn -Key 'Service'  -TextKey 'agsreq.col.service' -Wide),
            (New-PMColumn -Key 'Requests' -TextKey 'agsreq.col.requests' -Align 'right'),
            (New-PMColumn -Key 'Share'    -TextKey 'agsreq.col.share' -Align 'right'),
            (New-PMColumn -Key 'Avg'      -TextKey 'agsreq.col.avg' -Align 'right'),
            (New-PMColumn -Key 'Max'      -TextKey 'agsreq.col.max' -Align 'right'),
            (New-PMColumn -Key 'Issues'   -TextKey 'agsreq.col.issues' -Align 'right')
        )
        $rows = @()
        foreach ($s in ($svcList | Select-Object -First $topCount)) {
            if ($s.Req -gt 0) { $avg = '{0:N2}' -f ($s.Tot / $s.Req) } else { $avg = '-' }
            if ($grandTotal -gt 0) { $share = '{0:N1}%' -f (100 * $s.Req / $grandTotal) } else { $share = '-' }
            $rows += New-PMRow -Values @{
                Service  = $s.Service
                Requests = ('{0:N0}' -f $s.Req)
                Share    = $share
                Avg      = $avg
                Max      = ('{0:N2}' -f $s.Max)
                Issues   = ('{0:N0}' -f ($s.Err + $s.Tmo))
            }
        }

        # ---- chart: total requests per DAY, every calendar day between the
        # first and last day with data (ArcGIS writes no file for a day with
        # no requests, so gaps are drawn as zero rather than skipped).
        $chart = $null
        $dayKeys = @($dayTotals.Keys | Sort-Object)
        if ($dayKeys.Count -ge 2) {
            $inv    = [System.Globalization.CultureInfo]::InvariantCulture
            $d0     = [datetime]::ParseExact($dayKeys[0], 'yyyy-MM-dd', $inv)
            $d1     = [datetime]::ParseExact($dayKeys[$dayKeys.Count - 1], 'yyyy-MM-dd', $inv)
            $xLabels = @(); $yValues = @()
            for ($d = $d0; $d -le $d1; $d = $d.AddDays(1)) {
                $k = $d.ToString('yyyy-MM-dd', $inv)
                $xLabels += $k
                $yValues += [double]$dayTotals[$k]
            }
            $yMax = ($yValues | Measure-Object -Maximum).Maximum
            if ($yMax -le 0) { $yMax = 1 }
            $yMax = [math]::Ceiling($yMax * 1.1)
            $seriesName = Get-PMText -Key 'agsreq.chart.series'
            $caption    = Get-PMText -Key 'agsreq.chart.caption' -Values @($xLabels.Count, $xLabels[0], $xLabels[$xLabels.Count - 1])
            $chart = New-PMLineChart -XLabels $xLabels `
                -Series @([pscustomobject]@{ TitleTh = $seriesName.Th; TitleEn = $seriesName.En; Values = $yValues }) `
                -YMin 0 -YMax $yMax -YUnit '' -RoundTicks `
                -CaptionTh $caption.Th -CaptionEn $caption.En
        }
        $status = 'OK'
        if ($dupFiles.Count -gt 0) { $status = 'WARN' }

        return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status $status `
            -SummaryKey 'agsreq.summary.ok' `
            -SummaryValues @([int64]$grandTotal, $svcList.Count, $months.Count, $months[0], $months[$months.Count - 1]) `
            -Columns $columns -Rows $rows -Findings $findings -Chart $chart `
            -Raw ([pscustomobject]@{
                StatisticsPath = $loc.Path
                PathSource     = $loc.Source
                FilesRead      = $fileCount
                NodeFiles      = $nodeFiles
                DuplicateFiles = $dupFiles
                SkippedFiles   = $badFiles
                CsvPath        = $csvPath
                Months         = $months
                DayTotals      = $dayTotals
                MonthTotals    = $monthTotals
                GrandTotal     = $grandTotal
                Services       = @($svcList | ForEach-Object {
                                    [pscustomobject]@{ Service = $_.Service; Requests = $_.Req; Errors = $_.Err; Timeouts = $_.Tmo
                                                       AvgSec = $(if ($_.Req -gt 0) { [math]::Round($_.Tot / $_.Req, 3) } else { $null })
                                                       MaxSec = $_.Max; ByMonth = $_.Months }
                                 })
            })
    }
    finally {
        Restore-PMArcGISCertificatePolicy
    }
}

Register-PMCheck -Id 'AGSREQ' -TitleKey 'agsreq.title' -Function 'Invoke-PMCheckArcGISRequestStats'
