# PMtools check - ArcGIS Server per-service request totals, read from the
# site's own usage statistics files (*.dat-u). ASCII-only; text comes from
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
# One row per service per 30-minute slot (timestamps fall on :00 and :30).
# Files are read by column POSITION, so older 9-column files and newer
# 13-column files can sit in the same folder. Only *.dat-u is read:
# .dat-i (instance stats), .dat-uu (per-user, uncommitted) and .dat-l
# (lifecycle) would inflate or distort the counts.
#
# Interval and time range (all optional; environment variable first, then
# settings.json):
#   PM_STATS_INTERVAL / ArcGIS.RequestStatsInterval
#       30min | Hour | Day | Week | Month (default Month). The period each
#       CSV column and table total is summed over. Week starts on Monday.
#   PM_STATS_FROM / ArcGIS.RequestStatsFrom   (inclusive)
#   PM_STATS_TO   / ArcGIS.RequestStatsTo     (exclusive when a time is given;
#       a date alone means "to the end of that day", yyyy-MM alone "to the end
#       of that month")
#       yyyy-MM-dd, yyyy-MM-dd HH:mm or yyyy-MM. A Buddhist Era year (> 2400)
#       is converted. Start-PMCheck.ps1 -StatsInterval/-StatsFrom/-StatsTo,
#       the menu and the GUI all set the environment variables.
# Times are in the machine's local time zone, or a fixed offset when
# ArcGIS.RequestStatsUtcOffsetHours is set - the same zone for the range and
# for the period boundaries.
# Service names are matched case-insensitively - ArcGIS treats Forest_Report
# and Forest_report as one service, and the sample logs contain both spellings.

$Script:PMStatsIntervals = @('30min', 'Hour', 'Day', 'Week', 'Month')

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

# ---------------------------------------------------------------------
# Interval / time range
# ---------------------------------------------------------------------

function Resolve-PMStatsInterval {
    # Normalises what an operator may type to one of $Script:PMStatsIntervals.
    # Blank -> Month (the original behaviour). Anything else unknown throws.
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return 'Month' }
    switch -Regex ($Text.Trim().ToLowerInvariant()) {
        '^(30|30m|30min|30mins|30minutes|halfhour|half-hour)$' { return '30min' }
        '^(h|hr|hour|hours|hourly)$'                          { return 'Hour' }
        '^(d|day|days|daily)$'                                { return 'Day' }
        '^(w|wk|week|weeks|weekly)$'                          { return 'Week' }
        '^(m|mo|month|months|monthly)$'                       { return 'Month' }
    }
    throw ("Unknown statistics interval '{0}'. Use 30min, Hour, Day, Week or Month." -f $Text)
}

function ConvertFrom-PMStatsTimeText {
    # Parses a range bound. Returns $null for blank, a [datetime] (wall-clock
    # time in the reporting zone) otherwise, or throws on text it cannot read.
    # -IsEnd turns a date-only bound into the start of the NEXT day (and a
    # month-only bound into the start of the next month) so "To 2025-11-30"
    # includes the whole of 30 November.
    param([string]$Text, [switch]$IsEnd)

    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim().Replace('T', ' ').Replace('/', '-')
    $t = [regex]::Replace($t, '\s+', ' ')

    # Buddhist Era year (2568 = 2025). Done on the text, before parsing, so a
    # 29 February that only exists in the Common Era year still parses.
    $m = [regex]::Match($t, '^(\d{4})(.*)$')
    if ($m.Success -and [int]$m.Groups[1].Value -gt 2400) {
        $t = ([int]$m.Groups[1].Value - 543).ToString('0000') + $m.Groups[2].Value
    }

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $sty = [System.Globalization.DateTimeStyles]::None
    $dt  = [datetime]::MinValue

    foreach ($f in @('yyyy-M-d H:mm:ss', 'yyyy-M-d H:mm', 'yyyy-M-d H')) {
        if ([datetime]::TryParseExact($t, $f, $inv, $sty, [ref]$dt)) { return $dt }
    }
    if ([datetime]::TryParseExact($t, 'yyyy-M-d', $inv, $sty, [ref]$dt)) {
        if ($IsEnd) { return $dt.AddDays(1) } else { return $dt }
    }
    if ([datetime]::TryParseExact($t, 'yyyy-M', $inv, $sty, [ref]$dt)) {
        if ($IsEnd) { return $dt.AddMonths(1) } else { return $dt }
    }
    throw ("Cannot read the date/time '{0}'. Use yyyy-MM-dd, yyyy-MM-dd HH:mm or yyyy-MM." -f $Text)
}

function Get-PMStatsOption {
    # Environment variable (GUI, menu, Start-PMCheck parameters) wins over
    # settings.json.
    param([string]$EnvName, [string]$SettingPath)
    $v = [string][Environment]::GetEnvironmentVariable($EnvName)
    if (-not [string]::IsNullOrWhiteSpace($v)) { return $v.Trim() }
    $s = Get-PMSetting -Path $SettingPath -Default ''
    if ($null -eq $s) { return '' }
    return ([string]$s).Trim()
}

function Get-PMStatsBucketStart {
    param([datetime]$Time, [string]$Interval)
    switch ($Interval) {
        '30min' { return New-Object DateTime ($Time.Year, $Time.Month, $Time.Day, $Time.Hour, ([int][math]::Floor($Time.Minute / 30) * 30), 0) }
        'Hour'  { return New-Object DateTime ($Time.Year, $Time.Month, $Time.Day, $Time.Hour, 0, 0) }
        'Day'   { return $Time.Date }
        'Week'  { $d = $Time.Date; return $d.AddDays(-(((7 + [int]$d.DayOfWeek) - 1) % 7)) }   # Monday
        default { return New-Object DateTime ($Time.Year, $Time.Month, 1) }
    }
}

function Step-PMStatsBucket {
    param([datetime]$Time, [string]$Interval)
    switch ($Interval) {
        '30min' { return $Time.AddMinutes(30) }
        'Hour'  { return $Time.AddHours(1) }
        'Day'   { return $Time.AddDays(1) }
        'Week'  { return $Time.AddDays(7) }
        default { return $Time.AddMonths(1) }
    }
}

function Format-PMStatsBucket {
    # Sortable key; also what the chart and the long CSV show.
    param([datetime]$Time, [string]$Interval)
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    switch ($Interval) {
        '30min' { return $Time.ToString('yyyy-MM-dd HH:mm', $inv) }
        'Hour'  { return $Time.ToString('yyyy-MM-dd HH:00', $inv) }
        'Month' { return $Time.ToString('yyyy-MM', $inv) }
        default { return $Time.ToString('yyyy-MM-dd', $inv) }   # Day, Week (week = its Monday)
    }
}

function Format-PMStatsCsvHead {
    # Column heading in the wide CSV. Month keeps the original tool's
    # "Nov-2025" so existing spreadsheets keep working.
    param([datetime]$Time, [string]$Interval)
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    switch ($Interval) {
        'Month' { return $Time.ToString('MMM-yyyy', $inv) }
        'Week'  { return 'Week-' + $Time.ToString('yyyy-MM-dd', $inv) }
        default { return Format-PMStatsBucket -Time $Time -Interval $Interval }
    }
}

function Get-PMStatsBucketList {
    # Every bucket from $First to $Last inclusive (both already bucket starts).
    param([datetime]$First, [datetime]$Last, [string]$Interval, [int]$Limit = 200000)
    $list = New-Object System.Collections.Generic.List[datetime]
    $t = $First
    while ($t -le $Last -and $list.Count -lt $Limit) {
        $list.Add($t)
        $t = Step-PMStatsBucket -Time $t -Interval $Interval
    }
    return , $list
}

# ---------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------

function Read-PMArcGISStatFile {
    # Folds one .dat-u file into $Acc (hashtable keyed "service|bucketkey")
    # and $SlotTotals (30-minute slot ticks -> requests, all services; used
    # for the chart at whatever granularity it ends up with).
    # Returns the number of data rows used (inside the time range).
    param(
        [string]$Path,
        [hashtable]$Acc,
        [hashtable]$Names,        # lower-case path -> display name (most frequent spelling kept by caller)
        [hashtable]$TimeCache,    # epoch ms -> @{ Keep; Bucket; Slot }
        [hashtable]$SlotTotals,
        $Ctx                      # FixedOffset, From, To, Interval
    )
    $used = 0
    $ci = [System.Globalization.CultureInfo]::InvariantCulture
    $st = [System.Globalization.NumberStyles]::Float
    $sr = New-Object System.IO.StreamReader($Path, [System.Text.Encoding]::UTF8, $true)
    try {
        while ($null -ne ($line = $sr.ReadLine())) {
            if ($line.Length -lt 5) { continue }
            $f = $line.Split(',')
            if ($f.Count -lt 3) { continue }

            $svc = $f[1].Trim()
            if ($svc.Length -eq 0) { continue }

            $ms = 0.0; $req = 0.0
            if (-not [double]::TryParse($f[0], $st, $ci, [ref]$ms)) { continue }
            if (-not [double]::TryParse($f[2], $st, $ci, [ref]$req)) { continue }

            # Every service in a slot shares the timestamp, so the date work
            # is done once per slot, not once per row.
            $tc = $TimeCache[$ms]
            if ($null -eq $tc) {
                $dto = [DateTimeOffset]::FromUnixTimeMilliseconds([int64]$ms)
                if ($null -ne $Ctx.FixedOffset) { $local = $dto.ToOffset($Ctx.FixedOffset).DateTime }
                else                            { $local = $dto.ToLocalTime().DateTime }
                $keep = $true
                if ($null -ne $Ctx.From -and $local -lt $Ctx.From) { $keep = $false }
                if ($null -ne $Ctx.To   -and $local -ge $Ctx.To)   { $keep = $false }
                $tc = @{
                    Keep   = $keep
                    Bucket = (Format-PMStatsBucket -Time (Get-PMStatsBucketStart -Time $local -Interval $Ctx.Interval) -Interval $Ctx.Interval)
                    Slot   = (Get-PMStatsBucketStart -Time $local -Interval '30min').Ticks
                }
                $TimeCache[$ms] = $tc
            }
            if (-not $tc.Keep) { continue }

            $SlotTotals[$tc.Slot] = [double]$SlotTotals[$tc.Slot] + $req

            $err = 0.0; $tmo = 0.0; $mx = 0.0; $tot = 0.0
            if ($f.Count -ge 9) {
                $n = 0.0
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

            $key = $lower + '|' + $tc.Bucket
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

function Split-PMServicePath {
    # "Folder/Name.Type" -> Folder, Name, Type (root services: Folder = Root).
    param([string]$Service)
    $slash = $Service.IndexOf('/')
    if ($slash -ge 0) { $folder = $Service.Substring(0, $slash); $rest = $Service.Substring($slash + 1) }
    else              { $folder = 'Root'; $rest = $Service }
    $dot = $rest.LastIndexOf('.')
    if ($dot -ge 0) { $nm = $rest.Substring(0, $dot); $ty = $rest.Substring($dot + 1) } else { $nm = $rest; $ty = 'Unknown' }
    return [pscustomobject]@{ Folder = $folder; Name = $nm; Type = $ty }
}

function Invoke-PMCheckArcGISRequestStats {

    try {
        # ---- interval and range first: a typo should fail before any
        # file is touched, with a message that says what to type instead.
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        try {
            $interval = Resolve-PMStatsInterval -Text (Get-PMStatsOption -EnvName 'PM_STATS_INTERVAL' -SettingPath 'ArcGIS.RequestStatsInterval')
            $fromText = Get-PMStatsOption -EnvName 'PM_STATS_FROM' -SettingPath 'ArcGIS.RequestStatsFrom'
            $toText   = Get-PMStatsOption -EnvName 'PM_STATS_TO'   -SettingPath 'ArcGIS.RequestStatsTo'
            $from = ConvertFrom-PMStatsTimeText -Text $fromText
            $to   = ConvertFrom-PMStatsTimeText -Text $toText -IsEnd
            if ($null -ne $from -and $null -ne $to -and $to -le $from) {
                throw ("The end of the range ({0}) is not after its start ({1})." -f $toText, $fromText)
            }
        }
        catch {
            return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'WARN' `
                -SummaryKey 'agsreq.summary.badoption' -SummaryValues @($_.Exception.Message) `
                -Findings @(New-PMFinding -Severity 'WARN' -TextKey 'agsreq.finding.badoption' -Values @($_.Exception.Message))
        }
        $fromLabel = '-'; $toLabel = '-'
        if ($null -ne $from) { $fromLabel = $from.ToString('yyyy-MM-dd HH:mm', $inv) }
        if ($null -ne $to)   { $toLabel   = $to.ToString('yyyy-MM-dd HH:mm', $inv) }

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
        $ctx = [pscustomobject]@{ FixedOffset = $fixedOffset; From = $from; To = $to; Interval = $interval }

        $acc        = @{}
        $names      = @{}
        $timeCache  = @{}
        $slotTotals = @{}
        $nodeFiles  = @{}
        $seenFiles  = @{}
        $dupFiles   = @()
        $badFiles   = @()
        $fileCount  = 0
        $outOfRange = 0

        $files = @(Get-ChildItem -LiteralPath $loc.Path -Recurse -File -Filter '*.dat-u' -ErrorAction SilentlyContinue |
                   Sort-Object FullName)

        foreach ($file in $files) {
            if ($file.Length -le 0) { continue }

            # Files are named <machine>-yyyy-MM-dd.dat-u, one per day. Skip the
            # ones clearly outside the range without opening them; a day of
            # margin either side covers the file day being UTC while the range
            # is local time.
            $dm = [regex]::Match($file.Name, '(\d{4}-\d{2}-\d{2})\.dat-u$')
            if ($dm.Success -and ($null -ne $from -or $null -ne $to)) {
                $fd = [datetime]::MinValue
                if ([datetime]::TryParseExact($dm.Groups[1].Value, 'yyyy-MM-dd', $inv, [System.Globalization.DateTimeStyles]::None, [ref]$fd)) {
                    if (($null -ne $from -and $fd -lt $from.Date.AddDays(-1)) -or
                        ($null -ne $to   -and $fd -gt $to.Date.AddDays(1))) { $outOfRange++; continue }
                }
            }

            # The same file name twice (a copied Backup folder, say) would
            # double every count. Keep the first, report the rest.
            $fnKey = $file.Name.ToLowerInvariant()
            if ($seenFiles.ContainsKey($fnKey)) { $dupFiles += $file.FullName; continue }
            $seenFiles[$fnKey] = $true

            try {
                $n = Read-PMArcGISStatFile -Path $file.FullName -Acc $acc -Names $names -TimeCache $timeCache -SlotTotals $slotTotals -Ctx $ctx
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
            if ($null -ne $from -or $null -ne $to) {
                return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'INFO' `
                    -SummaryKey 'agsreq.summary.norange' -SummaryValues @($fromLabel, $toLabel, $loc.Path)
            }
            return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status 'INFO' `
                -SummaryKey 'agsreq.summary.nodata' -SummaryValues @($loc.Path)
        }

        # ---- fold the accumulator into per-service / per-period views -----
        $display = @{}
        foreach ($k in $names.Keys) {
            $display[$k] = ($names[$k].GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1).Key
        }

        $periodTotals = @{}
        $services     = @{}
        foreach ($key in $acc.Keys) {
            $bar = $key.LastIndexOf('|')
            $svcKey = $key.Substring(0, $bar); $period = $key.Substring($bar + 1)
            $a = $acc[$key]

            $periodTotals[$period] = [double]$periodTotals[$period] + $a.Req

            $s = $services[$svcKey]
            if ($null -eq $s) {
                $s = [pscustomobject]@{ Service = $display[$svcKey]; Req = 0.0; Err = 0.0; Tmo = 0.0; Max = 0.0; Tot = 0.0; Periods = @{} }
                $services[$svcKey] = $s
            }
            $s.Req += $a.Req; $s.Err += $a.Err; $s.Tot += $a.Tot; $s.Tmo += $a.Tmo
            if ($a.Max -gt $s.Max) { $s.Max = $a.Max }
            $s.Periods[$period] = $a.Req
        }

        # Every period from the first to the last, gaps included (ArcGIS writes
        # nothing for a slot without requests). With a range given the columns
        # follow the range - clipped to now, so an open-ended "To" next year
        # does not produce empty columns for months that have not happened.
        $slotKeys  = @($slotTotals.Keys | Sort-Object)
        $firstData = New-Object DateTime ([int64]$slotKeys[0])
        $lastData  = New-Object DateTime ([int64]$slotKeys[$slotKeys.Count - 1])
        $now       = Get-Date
        if ($null -ne $fixedOffset) { $now = [DateTimeOffset]::UtcNow.ToOffset($fixedOffset).DateTime }

        # A bound more than a year away from the data (From 2000-01-01, say)
        # is clipped to the data so a fine interval cannot explode into
        # hundreds of thousands of empty columns.
        $spanStart = $firstData
        if ($null -ne $from -and ($firstData - $from).TotalDays -le 366) { $spanStart = $from }
        $spanEnd = $lastData
        if ($null -ne $to) {
            $spanEnd = $to.AddTicks(-1)
            if ($spanEnd -gt $now) { $spanEnd = $now }
            if ($spanEnd -lt $lastData -or ($spanEnd - $lastData).TotalDays -gt 366) { $spanEnd = $lastData }
        }
        $bucketTimes = Get-PMStatsBucketList -First (Get-PMStatsBucketStart -Time $spanStart -Interval $interval) `
                                             -Last  (Get-PMStatsBucketStart -Time $spanEnd   -Interval $interval) -Interval $interval
        $periods     = @($bucketTimes | ForEach-Object { Format-PMStatsBucket -Time $_ -Interval $interval })
        $grandTotal  = ($periodTotals.Values | Measure-Object -Sum).Sum
        $svcList     = @($services.Values | Sort-Object Req -Descending)
        $topCount    = [int](Get-PMSetting -Path 'ArcGIS.TopServiceCount' -Default 10)

        # ---- CSV ------------------------------------------------------------
        # Wide (default): Folder, Service_Name, Service_Type, Full_Path, one
        # column per period, Total_Requests, then a GRAND TOTAL row - for
        # Month exactly the layout of the original Total_Request_from_Stat
        # tool (columns named like Nov-2025). Excel stops at 16,384 columns,
        # so a fine interval over a long range switches to the long layout
        # instead: one row per service per period that has requests.
        # UTF-8 with BOM so Thai names open correctly in Excel. The file name
        # keeps the Summary_ArcGIS_Total_Requests_ prefix (the original tool
        # skips it on re-read, and the GUI looks for it).
        $csvPath  = ''
        $csvLong  = $false
        $maxWide  = [int](Get-PMSetting -Path 'ArcGIS.RequestStatsMaxCsvColumns' -Default 16000)
        try {
            $outRoot = Get-PMOutputRoot
            if ($outRoot) {
                if (-not (Test-Path -LiteralPath $outRoot)) { New-Item -ItemType Directory -Path $outRoot -Force | Out-Null }
                $suffix = ''
                if ($interval -ne 'Month') { $suffix = '_' + $interval }
                $csvPath = Join-Path $outRoot ("Summary_ArcGIS_Total_Requests_{0}_{1}{2}.csv" -f $env:COMPUTERNAME, (Get-Date).ToString('yyyyMMdd-HHmm'), $suffix)

                $q = { param($v) $s = [string]$v; if ($s -match '[",\r\n]') { '"' + $s.Replace('"', '""') + '"' } else { $s } }
                $csvSorted = @($svcList | ForEach-Object {
                    $p = Split-PMServicePath -Service $_.Service
                    [pscustomobject]@{ Folder = $p.Folder; Name = $p.Name; Type = $p.Type; Svc = $_ }
                } | Sort-Object Folder, Name)

                $sb = New-Object System.Text.StringBuilder
                $csvLong = ($periods.Count -gt $maxWide)
                if (-not $csvLong) {
                    $heads = @($bucketTimes | ForEach-Object { Format-PMStatsCsvHead -Time $_ -Interval $interval })
                    $head  = @('Folder', 'Service_Name', 'Service_Type', 'Full_Path') + $heads + @('Total_Requests')
                    [void]$sb.Append(((@($head) | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")
                    foreach ($r in $csvSorted) {
                        $cells = @($r.Folder, $r.Name, $r.Type, $r.Svc.Service)
                        foreach ($p in $periods) { $cells += [int64]$r.Svc.Periods[$p] }
                        $cells += [int64]$r.Svc.Req
                        [void]$sb.Append((($cells | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")
                    }
                    $gt = @('GRAND TOTAL', '', '', '')
                    foreach ($p in $periods) { $gt += [int64]$periodTotals[$p] }
                    $gt += [int64]$grandTotal
                    [void]$sb.Append((($gt | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")
                }
                else {
                    [void]$sb.Append("Period,Folder,Service_Name,Service_Type,Full_Path,Requests`r`n")
                    foreach ($p in $periods) {
                        foreach ($r in $csvSorted) {
                            $v = $r.Svc.Periods[$p]
                            if ($null -eq $v -or $v -le 0) { continue }
                            $cells = @($p, $r.Folder, $r.Name, $r.Type, $r.Svc.Service, [int64]$v)
                            [void]$sb.Append((($cells | ForEach-Object { & $q $_ }) -join ',')).Append("`r`n")
                        }
                    }
                }
                [System.IO.File]::WriteAllText($csvPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
            }
        }
        catch { $csvPath = '' }

        # ---- findings ------------------------------------------------------
        $findings = @()
        if ($null -ne $from -or $null -ne $to) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.range' -Values @($fromLabel, $toLabel, $outOfRange)
        }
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

        # Periods that do not cover their full length: cut by the range at
        # either end, or the one still running now.
        $partial = @()
        if ($null -ne $from -and (Get-PMStatsBucketStart -Time $from -Interval $interval) -ne $from) {
            $partial += Format-PMStatsBucket -Time (Get-PMStatsBucketStart -Time $from -Interval $interval) -Interval $interval
        }
        $lastStart = $bucketTimes[$bucketTimes.Count - 1]
        $lastEnd   = Step-PMStatsBucket -Time $lastStart -Interval $interval
        if (($null -ne $to -and $to -lt $lastEnd) -or ($now -lt $lastEnd)) {
            $k = Format-PMStatsBucket -Time $lastStart -Interval $interval
            if ($partial -notcontains $k) { $partial += $k }
        }
        if ($partial.Count -gt 0) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.partial' -Values @(($partial -join ', '))
        }

        $timeoutTotal = ($svcList | Measure-Object -Property Tmo -Sum).Sum
        if ($timeoutTotal -gt 0) {
            $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.timeouts' -Values @([int64]$timeoutTotal)
        }
        if ($csvPath) {
            if ($csvLong) { $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.csvlong' -Values @($csvPath, $periods.Count) }
            else          { $findings += New-PMFinding -Severity 'INFO' -TextKey 'agsreq.finding.csv' -Values @($csvPath) }
        }

        # ---- table: top N services ----------------------------------------
        $columns = @(
            (New-PMColumn -Key 'Service'  -TextKey 'agsreq.col.service' -Wide),
            (New-PMColumn -Key 'Requests' -TextKey 'agsreq.col.requests' -Align 'right'),
            (New-PMColumn -Key 'Share'    -TextKey 'agsreq.col.share' -Align 'right'),
            (New-PMColumn -Key 'Peak'     -TextKey "agsreq.col.peak.$interval" -Align 'right'),
            (New-PMColumn -Key 'Avg'      -TextKey 'agsreq.col.avg' -Align 'right'),
            (New-PMColumn -Key 'Max'      -TextKey 'agsreq.col.max' -Align 'right'),
            (New-PMColumn -Key 'Issues'   -TextKey 'agsreq.col.issues' -Align 'right')
        )
        $rows = @()
        foreach ($s in ($svcList | Select-Object -First $topCount)) {
            if ($s.Req -gt 0) { $avg = '{0:N2}' -f ($s.Tot / $s.Req) } else { $avg = '-' }
            if ($grandTotal -gt 0) { $share = '{0:N1}%' -f (100 * $s.Req / $grandTotal) } else { $share = '-' }
            $peak = $s.Periods.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
            if ($peak) { $peakText = '{0} ({1:N0})' -f $peak.Key, $peak.Value } else { $peakText = '-' }
            $rows += New-PMRow -Values @{
                Service  = $s.Service
                Requests = ('{0:N0}' -f $s.Req)
                Share    = $share
                Peak     = $peakText
                Avg      = $avg
                Max      = ('{0:N2}' -f $s.Max)
                Issues   = ('{0:N0}' -f ($s.Err + $s.Tmo))
            }
        }

        # ---- chart: total requests over time, all services ---------------
        # Same granularity as the chosen interval, except Month, which keeps
        # the per-day line it always had (a dozen monthly points say little).
        # Coarsened step by step if the line would carry more points than a
        # report chart can show legibly.
        $chart     = $null
        $chartIv   = $interval
        if ($chartIv -eq 'Month') { $chartIv = 'Day' }
        $maxPoints = [int](Get-PMSetting -Path 'ArcGIS.RequestStatsMaxChartPoints' -Default 1500)
        $order     = $Script:PMStatsIntervals
        while ($true) {
            $cFirst = Get-PMStatsBucketStart -Time $spanStart -Interval $chartIv
            $cLast  = Get-PMStatsBucketStart -Time $spanEnd   -Interval $chartIv
            $cTimes = Get-PMStatsBucketList -First $cFirst -Last $cLast -Interval $chartIv -Limit ($maxPoints + 1)
            $pos    = [array]::IndexOf($order, $chartIv)
            if ($cTimes.Count -le $maxPoints -or $pos -ge ($order.Count - 1)) { break }
            $chartIv = $order[$pos + 1]
        }
        if ($cTimes.Count -ge 2) {
            $chartSum = @{}
            foreach ($sk in $slotKeys) {
                $ck = Format-PMStatsBucket -Time (Get-PMStatsBucketStart -Time (New-Object DateTime ([int64]$sk)) -Interval $chartIv) -Interval $chartIv
                $chartSum[$ck] = [double]$chartSum[$ck] + [double]$slotTotals[$sk]
            }
            $xLabels = @(); $yValues = @()
            foreach ($t in $cTimes) {
                $k = Format-PMStatsBucket -Time $t -Interval $chartIv
                $xLabels += $k
                $yValues += [double]$chartSum[$k]
            }
            $yMax = ($yValues | Measure-Object -Maximum).Maximum
            if ($yMax -le 0) { $yMax = 1 }
            $yMax = [math]::Ceiling($yMax * 1.1)
            $seriesName = Get-PMText -Key 'agsreq.chart.series'
            $caption    = Get-PMText -Key "agsreq.chart.caption.$chartIv" -Values @($xLabels.Count, $xLabels[0], $xLabels[$xLabels.Count - 1])
            $chart = New-PMLineChart -XLabels $xLabels `
                -Series @([pscustomobject]@{ TitleTh = $seriesName.Th; TitleEn = $seriesName.En; Values = $yValues }) `
                -YMin 0 -YMax $yMax -YUnit '' -RoundTicks `
                -CaptionTh $caption.Th -CaptionEn $caption.En
        }

        $status = 'OK'
        if ($dupFiles.Count -gt 0) { $status = 'WARN' }

        # Per-day totals stay in the raw data whatever the interval.
        $dayTotals = @{}
        foreach ($sk in $slotKeys) {
            $dk = (New-Object DateTime ([int64]$sk)).ToString('yyyy-MM-dd', $inv)
            $dayTotals[$dk] = [double]$dayTotals[$dk] + [double]$slotTotals[$sk]
        }

        return New-PMResult -Id 'AGSREQ' -TitleKey 'agsreq.title' -Status $status `
            -SummaryKey "agsreq.summary.ok.$interval" `
            -SummaryValues @([int64]$grandTotal, $svcList.Count, $periods.Count, $periods[0], $periods[$periods.Count - 1]) `
            -Columns $columns -Rows $rows -Findings $findings -Chart $chart `
            -Raw ([pscustomobject]@{
                StatisticsPath  = $loc.Path
                PathSource      = $loc.Source
                Interval        = $interval
                From            = $fromLabel
                To              = $toLabel
                ChartInterval   = $chartIv
                FilesRead       = $fileCount
                FilesOutOfRange = $outOfRange
                NodeFiles       = $nodeFiles
                DuplicateFiles  = $dupFiles
                SkippedFiles    = $badFiles
                CsvPath         = $csvPath
                CsvLayout       = $(if ($csvLong) { 'long' } else { 'wide' })
                Periods         = $periods
                PeriodTotals    = $periodTotals
                DayTotals       = $dayTotals
                GrandTotal      = $grandTotal
                Services        = @($svcList | ForEach-Object {
                                    [pscustomobject]@{ Service = $_.Service; Requests = $_.Req; Errors = $_.Err; Timeouts = $_.Tmo
                                                       AvgSec = $(if ($_.Req -gt 0) { [math]::Round($_.Tot / $_.Req, 3) } else { $null })
                                                       MaxSec = $_.Max; ByPeriod = $_.Periods }
                                  })
            })
    }
    finally {
        Restore-PMArcGISCertificatePolicy
    }
}

Register-PMCheck -Id 'AGSREQ' -TitleKey 'agsreq.title' -Function 'Invoke-PMCheckArcGISRequestStats'
