# =====================================================================
#  PMtools - Report.Html.ps1
#  Renders the check results into one self-contained HTML file.
#
#  ASCII-only. Every visible string comes from Config\i18n.json; the few
#  symbols used are emitted as HTML numeric entities.
#
#  No CDN, no external stylesheet, no remote font, no image request: the
#  finished file opens correctly on an isolated network and can be mailed
#  as a single attachment.
# =====================================================================

$Script:PMSeverityRank = @{ 'CRIT' = 0; 'ERROR' = 1; 'WARN' = 2; 'INFO' = 3 }

function Get-PMReportCss {
    return @'
:root{
  --ink:#222; --muted:#555; --faint:#888;
  --line:#b5b5b5; --line-soft:#dcdcdc; --paper:#fff; --head:#efefef;
  --ok-fg:#1d6b34; --warn-fg:#9a5b00; --crit-fg:#b3261e; --info-fg:#444; --err-fg:#7a3b0c;
}
*{box-sizing:border-box}
body{
  margin:0; padding:24px 12px 48px; background:#e6e6e6; color:var(--ink);
  font-family:"TH Sarabun New","TH SarabunPSK","Sarabun","Leelawadee UI",Tahoma,sans-serif;
  font-size:20px; line-height:1.45;
}
.sheet{max-width:1000px; margin:0 auto; background:var(--paper); border:1px solid #c8c8c8; padding:44px 56px 36px}

/* bilingual text: English is hidden until the reader asks (toolbar) */
.bi{display:block}
.bi .th{display:block}
.bi .en{display:block; font-size:.85em; color:var(--faint)}
body:not(.show-en) .en{display:none !important}

/* header */
.masthead{text-align:center; border-bottom:2px solid var(--ink); padding-bottom:10px; margin-bottom:14px}
.masthead .org{font-size:20px}
.masthead h1{margin:2px 0 0; font-size:28px; font-weight:700}
.masthead .sub{color:var(--muted)}
.metagrid{display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:0 28px; margin-bottom:22px}
.metagrid > div{display:flex; gap:8px}
.metagrid .k{font-weight:700; white-space:nowrap}
.metagrid .k::after{content:" :"}

/* sections */
section{margin-bottom:26px}
h2{margin:0 0 8px; font-size:24px; font-weight:700; border-bottom:1px solid var(--line); padding-bottom:3px}
h2 .en{font-size:.7em; font-weight:400; color:var(--faint); margin-left:8px}
h3{margin:16px 0 2px; font-size:21px; font-weight:700}
h3 .en{font-size:.75em; font-weight:400; color:var(--faint); margin-left:8px}
p{margin:2px 0 8px}
.note{color:var(--muted)}
.notice{margin:6px 0; color:var(--warn-fg)}

/* tables: plain grid */
.tablewrap{overflow-x:auto}
table{border-collapse:collapse; width:100%; font-size:18px; margin:4px 0 6px}
th,td{border:1px solid var(--line); padding:3px 8px; text-align:left; vertical-align:top}
thead th{background:var(--head); font-weight:700}
thead th .en{display:block; font-weight:400; font-size:.85em; color:var(--faint)}
td.num,th.num{text-align:right; white-space:nowrap}
td.ctr,th.ctr{text-align:center}
td.wide{min-width:260px}
td.no{width:52px; text-align:center}

/* status: coloured text only */
.st{font-weight:700; white-space:nowrap}
.st .en{font-weight:400; font-size:.85em}
.st-OK{color:var(--ok-fg)} .st-WARN{color:var(--warn-fg)} .st-CRIT{color:var(--crit-fg)}
.st-ERROR{color:var(--err-fg)} .st-INFO{color:var(--info-fg); font-weight:400}

details > summary{cursor:pointer; color:#1a4f8b; font-size:18px; margin:0 0 4px}
.anchor{scroll-margin-top:12px}
/* ---------- charts ---------- */
.chartbox{padding:16px 18px 4px}
.legend{display:flex; flex-wrap:wrap; gap:18px; margin-bottom:12px; font-size:15px}
.legend .item{display:flex; align-items:center; gap:8px}
.legend .sw{width:16px; height:3px; border-radius:2px; flex:none}
.legend .en{color:var(--faint); font-size:.86em; margin-left:4px}
.plotwrap{position:relative}
.plotwrap svg{display:block; width:100%; height:auto; overflow:visible}
.grid line{stroke:#e6eaef; stroke-width:1}
.axis text{fill:var(--faint); font-size:11px}
.serieslabel{font-size:11.5px; font-weight:700}
.crosshair{stroke:#94a3b4; stroke-width:1; opacity:0}
.cursordot{opacity:0}
.charttip{
  position:absolute; pointer-events:none; opacity:0;
  transform:translate(-50%,-115%); transition:opacity .08s;
  background:var(--paper); border:1px solid var(--line); border-radius:7px;
  padding:8px 11px; font-size:12.5px; white-space:nowrap; z-index:5;
  box-shadow:0 2px 10px rgba(16,26,40,.14);
}
.charttip .t{color:var(--faint); margin-bottom:4px}
.charttip .row{display:flex; align-items:center; gap:7px; line-height:1.5}
.charttip .sw{width:10px; height:10px; border-radius:2px; flex:none}
.charttip .v{font-weight:700; font-variant-numeric:tabular-nums; margin-left:auto; padding-left:10px}
.chartcap{font-size:12.5px; color:var(--faint); padding:10px 2px 2px}
.chartcap .en{display:block}

/* footer / toolbar */
footer{color:var(--faint); font-size:16px; border-top:1px solid var(--line-soft); margin-top:24px; padding-top:6px}
footer .en{display:block}
.toolbar{max-width:1000px; margin:0 auto 10px; text-align:right}
.btn{border:1px solid #999; background:#fff; color:var(--ink); border-radius:3px; padding:3px 12px; font-size:17px; cursor:pointer; font-family:inherit}
.btn:hover{background:#f3f3f3}

/* print: A4, government margins (top 2.5 / right 2 / bottom 2 / left 3 cm);
   the page-number margin box needs Chromium 131+, older builds omit it. */
@page{size:A4; margin:2.5cm 2cm 2cm 3cm; @top-center{content:"- " counter(page) " -"; font-family:"TH Sarabun New","TH SarabunPSK",Tahoma,sans-serif; font-size:14pt}}
@page:first{@top-center{content:none}}
@media print{
  .crosshair,.cursordot,.charttip{display:none !important}
  .chartbox{break-inside:avoid}
  html,body{background:#fff}
  body{padding:0; font-size:15pt}
  .sheet{max-width:none; border:none; padding:0}
  .toolbar{display:none !important}
  h2,h3{break-after:avoid}
  tr{break-inside:avoid}
  thead{display:table-header-group}
  .tablewrap{overflow:visible}
  details > summary{display:none}
  a{color:inherit; text-decoration:none}
}
'@
}

# Status as plain coloured text (the word itself carries the meaning, so it
# still reads in greyscale print). Wording is the official set, gov.status.*.
function Get-PMStatusBadge {
    param([string]$Status)
    $s = $Status.ToUpper()
    $t = Get-PMText -Key "gov.status.$s"
    return ('<span class="st st-{0}">{1}<span class="en"> / {2}</span></span>' -f $s, (ConvertTo-PMHtmlText $t.Th), (ConvertTo-PMHtmlText $t.En))
}
function Get-PMBiBlock {
    param([string]$Th, [string]$En, [string]$Class = 'bi')

    $out = '<span class="' + $Class + '"><span class="th">' + (ConvertTo-PMHtmlText $Th) + '</span>'
    if (-not [string]::IsNullOrWhiteSpace($En)) {
        $out += '<span class="en">' + (ConvertTo-PMHtmlText $En) + '</span>'
    }
    return $out + '</span>'
}

# Renders one result's data table. Any column key K is rendered bilingually when
# the row also carries "<K>En" - that is how Item/ItemEn and Result/ResultEn
# reach the page without the renderer knowing anything about those checks.
function Get-PMResultTable {
    param([object]$Result)

    if (-not $Result.Columns -or $Result.Columns.Count -eq 0) { return '' }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<div class="tablewrap"><table><thead><tr>')

    foreach ($col in $Result.Columns) {
        $cls = ''
        if ($col.Align -eq 'right')  { $cls = ' class="num"' }
        if ($col.Align -eq 'center') { $cls = ' class="ctr"' }
        [void]$sb.Append('<th' + $cls + '>' + (Get-PMBiBlock -Th $col.Th -En $col.En) + '</th>')
    }
    [void]$sb.Append('<th class="ctr">' + (Get-PMBiBlock -Th (Get-PMText -Key 'ui.col.status').Th -En (Get-PMText -Key 'ui.col.status').En) + '</th>')
    [void]$sb.Append('</tr></thead><tbody>')

    foreach ($row in $Result.Rows) {
        $rowStatus = [string]$row['_RowStatus']
        if ([string]::IsNullOrWhiteSpace($rowStatus)) { $rowClass = '' } else { $rowClass = ' class="r-' + $rowStatus.ToUpper() + '"' }
        [void]$sb.Append('<tr' + $rowClass + '>')

        foreach ($col in $Result.Columns) {
            $cls = ''
            if ($col.Align -eq 'right')  { $cls = ' class="num"' }
            if ($col.Align -eq 'center') { $cls = ' class="ctr"' }
            elseif ($col.Wide)           { $cls = ' class="wide"' }

            $value   = $row[$col.Key]
            $enValue = $row[($col.Key + 'En')]

            if ($null -ne $enValue -and -not [string]::IsNullOrWhiteSpace([string]$enValue)) {
                $cell = Get-PMBiBlock -Th ([string]$value) -En ([string]$enValue)
            }
            else {
                $cell = ConvertTo-PMHtmlText $value
            }
            [void]$sb.Append('<td' + $cls + '>' + $cell + '</td>')
        }

        if ([string]::IsNullOrWhiteSpace($rowStatus)) { $badge = '' } else { $badge = Get-PMStatusBadge -Status $rowStatus }
        [void]$sb.Append('<td class="ctr">' + $badge + '</td></tr>')
    }

    [void]$sb.Append('</tbody></table></div>')
    return $sb.ToString()
}

# Categorical series colours, assigned by slot in fixed order and never cycled.
# Validated against this report's white surface with the dataviz palette
# validator: adjacent CVD deltaE 26.5, normal-vision 29.0, both above the gate,
# all slots above 3:1 contrast. The tritan separation (7.6) sits in the band
# that requires a second channel besides hue, which is why every line carries a
# direct label at its right end in addition to the legend.
$Script:PMSeriesColor = @('#2a78d6', '#008300', '#eb6834', '#4a3aa7')

# Renders a time series as inline SVG: no chart library, no remote request, and
# it prints correctly. One shared y-axis for every series - a second y-scale
# would let the chart imply a correlation that is not in the data - which is why
# the check hands over CPU and memory both expressed as percentages.
function New-PMChartHtml {
    param([object]$Result)

    $chart = $Result.Chart
    if ($null -eq $chart) { return '' }
    if ($chart.Series.Count -eq 0) { return '' }

    $n = @($chart.Series[0].Values).Count
    if ($n -lt 2) { return '' }

    # viewBox units; the SVG then scales fluidly to the card width.
    $vbW = 920; $vbH = 300
    # The right margin holds the direct end labels. It is sized for a Thai
    # series name plus its value: Thai names run considerably longer than their
    # English equivalents, and at 104 units the memory label was clipped by the
    # card edge.
    $mL = 46; $mR = 168; $mT = 14; $mB = 40
    $plotW = $vbW - $mL - $mR
    $plotH = $vbH - $mT - $mB
    $plotR = $mL + $plotW
    $plotB = $mT + $plotH

    $yMin = [double]$chart.YMin
    $yMax = [double]$chart.YMax
    $range = $yMax - $yMin
    if ($range -le 0) { $range = 1 }

    # Precomputed positions are emitted with the data so the hover layer never
    # has to re-derive the scales in JavaScript.
    $xs = @()
    for ($i = 0; $i -lt $n; $i++) {
        $xs += [math]::Round(($mL + ($i / ($n - 1)) * $plotW), 1)
    }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<div class="chartbox">')

    # ---- legend (always present for two or more series) ----
    [void]$sb.Append('<div class="legend">')
    for ($s = 0; $s -lt $chart.Series.Count; $s++) {
        $color = $Script:PMSeriesColor[$s % $Script:PMSeriesColor.Count]
        [void]$sb.Append('<div class="item"><span class="sw" style="background:' + $color + '"></span>' +
            '<span>' + (ConvertTo-PMHtmlText $chart.Series[$s].TitleTh) + '</span>' +
            '<span class="en">' + (ConvertTo-PMHtmlText $chart.Series[$s].TitleEn) + '</span></div>')
    }
    [void]$sb.Append('</div>')

    [void]$sb.Append('<div class="plotwrap">')
    [void]$sb.Append('<svg viewBox="0 0 ' + $vbW + ' ' + $vbH + '" role="img" preserveAspectRatio="xMidYMid meet">')

    # ---- horizontal grid and y ticks (solid hairlines, never dashed) ----
    # Five values evenly spaced across YMin..YMax, not a hardcoded 0/25/50/75/100 -
    # that literal set only ever made sense for a 0-100 percent scale. For
    # YMin=0/YMax=100 (every chart before this one) this reproduces the exact
    # same five values, so existing charts render identically.
    # Rounded to whole numbers - a decimal on an axis label (e.g. "7375.8")
    # reads as false precision the underlying data does not actually have.
    [void]$sb.Append('<g class="grid">')
    $ticks = @()
    if ($chart.PSObject.Properties['RoundTicks'] -and $chart.RoundTicks) {
        # Snap each gridline to a round number rather than an even position -
        # opt-in only (see New-PMLineChart), so the CPU/Memory chart's
        # 0/25/50/75/100% is untouched. The round-to unit itself scales with
        # the chart's own magnitude: a request-count chart in the tens of
        # thousands reads better rounded to the nearest 100 than the nearest 1.
        if     ($yMax -ge 100) { $roundTo = 100 }
        elseif ($yMax -ge 10)  { $roundTo = 10 }
        else                   { $roundTo = 1 }
        for ($i = 0; $i -le 4; $i++) {
            $raw = $yMin + ($range * $i / 4)
            $ticks += [math]::Round($raw / $roundTo) * $roundTo
        }
    }
    else {
        for ($i = 0; $i -le 4; $i++) { $ticks += [math]::Round($yMin + ($range * $i / 4), 0) }
    }
    foreach ($t in $ticks) {
        $y = [math]::Round(($mT + (1 - (($t - $yMin) / $range)) * $plotH), 1)
        [void]$sb.Append('<line x1="' + $mL + '" y1="' + $y + '" x2="' + $plotR + '" y2="' + $y + '"/>')
    }
    [void]$sb.Append('</g><g class="axis">')
    foreach ($t in $ticks) {
        $y = [math]::Round(($mT + (1 - (($t - $yMin) / $range)) * $plotH), 1)
        [void]$sb.Append('<text x="' + ($mL - 9) + '" y="' + ($y + 4) + '" text-anchor="end">' + $t + $chart.YUnit + '</text>')
    }

    # ---- x labels: about six, with the outer two anchored inward so they
    #      cannot overflow the plot ----
    $labelCount = [math]::Min(6, $n)
    for ($k = 0; $k -lt $labelCount; $k++) {
        if ($labelCount -eq 1) { $idx = 0 } else { $idx = [int][math]::Round((($n - 1) * $k) / ($labelCount - 1)) }
        if ($k -eq 0)                    { $anchor = 'start' }
        elseif ($k -eq $labelCount - 1)  { $anchor = 'end' }
        else                             { $anchor = 'middle' }
        [void]$sb.Append('<text x="' + $xs[$idx] + '" y="' + ($plotB + 20) + '" text-anchor="' + $anchor + '">' +
            (ConvertTo-PMHtmlText $chart.XLabels[$idx]) + '</text>')
    }
    [void]$sb.Append('</g>')

    # ---- the series themselves ----
    $seriesJson = @()
    $endLabels  = @()

    for ($s = 0; $s -lt $chart.Series.Count; $s++) {

        $color  = $Script:PMSeriesColor[$s % $Script:PMSeriesColor.Count]
        $values = @($chart.Series[$s].Values)
        $ys     = @()
        $pts    = @()

        for ($i = 0; $i -lt $n; $i++) {
            $v = [double]$values[$i]
            $y = [math]::Round(($mT + (1 - (($v - $yMin) / $range)) * $plotH), 1)
            $ys  += $y
            $pts += ("{0},{1}" -f $xs[$i], $y)
        }

        [void]$sb.Append('<polyline fill="none" stroke="' + $color + '" stroke-width="2" ' +
            'stroke-linejoin="round" stroke-linecap="round" points="' + ($pts -join ' ') + '"/>')

        $endLabels += [pscustomobject]@{
            Y     = $ys[$n - 1]
            Color = $color
            Text  = ("{0} {1}{2}" -f $chart.Series[$s].TitleTh, [math]::Round([double]$values[$n - 1], 1), $chart.YUnit)
        }

        $seriesJson += [pscustomobject]@{
            name   = $chart.Series[$s].TitleTh
            nameEn = $chart.Series[$s].TitleEn
            color  = $color
            values = @($values | ForEach-Object { [math]::Round([double]$_, 1) })
            ys     = $ys
        }
    }

    # ---- direct end labels: the second channel besides hue, and the reason a
    #      reader never has to consult the legend to identify a line ----
    $sorted = @($endLabels | Sort-Object Y)
    for ($i = 1; $i -lt $sorted.Count; $i++) {
        if (($sorted[$i].Y - $sorted[$i - 1].Y) -lt 14) { $sorted[$i].Y = $sorted[$i - 1].Y + 14 }
    }
    foreach ($lab in $sorted) {
        [void]$sb.Append('<text class="serieslabel" x="' + ($plotR + 9) + '" y="' + ($lab.Y + 4) + '" fill="' + $lab.Color + '">' +
            (ConvertTo-PMHtmlText $lab.Text) + '</text>')
    }

    # ---- hover layer: one full-height capture rect, so the target is the whole
    #      column rather than a pinpoint on the line ----
    [void]$sb.Append('<line class="crosshair" x1="0" y1="' + $mT + '" x2="0" y2="' + $plotB + '"/>')
    for ($s = 0; $s -lt $chart.Series.Count; $s++) {
        $color = $Script:PMSeriesColor[$s % $Script:PMSeriesColor.Count]
        [void]$sb.Append('<circle class="cursordot" data-s="' + $s + '" r="4.5" fill="' + $color + '" stroke="#ffffff" stroke-width="2"/>')
    }
    [void]$sb.Append('<rect class="hit" x="' + $mL + '" y="' + $mT + '" width="' + $plotW + '" height="' + $plotH + '" fill="transparent"/>')
    [void]$sb.Append('</svg>')

    [void]$sb.Append('<div class="charttip"></div>')

    $payload = [pscustomobject]@{
        vbW = $vbW; vbH = $vbH
        xs = $xs
        labels = @($chart.XLabels)
        unit = $chart.YUnit
        series = $seriesJson
    }
    $json = $payload | ConvertTo-Json -Depth 6 -Compress
    # Only the closing-tag sequence can break out of a script element.
    $json = $json.Replace('</', '<\/')
    [void]$sb.Append('<script type="application/json" class="chartdata">' + $json + '</script>')

    [void]$sb.Append('</div>')   # .plotwrap

    if (-not [string]::IsNullOrWhiteSpace($chart.CaptionTh)) {
        [void]$sb.Append('<div class="chartcap">' + (ConvertTo-PMHtmlText $chart.CaptionTh) +
            '<span class="en">' + (ConvertTo-PMHtmlText $chart.CaptionEn) + '</span></div>')
    }

    [void]$sb.Append('</div>')   # .chartbox
    return $sb.ToString()
}

function Get-PMChartScript {
    return @'
(function () {
  document.querySelectorAll(".plotwrap").forEach(function (wrap) {
    var node = wrap.querySelector("script.chartdata");
    if (!node) { return; }
    var d = JSON.parse(node.textContent);

    var svg  = wrap.querySelector("svg");
    var hit  = wrap.querySelector("rect.hit");
    var line = wrap.querySelector(".crosshair");
    var dots = wrap.querySelectorAll(".cursordot");
    var tip  = wrap.querySelector(".charttip");

    function nearest(clientX) {
      var box = svg.getBoundingClientRect();
      var x = ((clientX - box.left) / box.width) * d.vbW;
      var best = 0, bestDist = Infinity;
      for (var i = 0; i < d.xs.length; i++) {
        var dist = Math.abs(d.xs[i] - x);
        if (dist < bestDist) { bestDist = dist; best = i; }
      }
      return best;
    }

    function show(i) {
      line.setAttribute("x1", d.xs[i]);
      line.setAttribute("x2", d.xs[i]);
      line.style.opacity = 1;

      var top = d.vbH;
      dots.forEach(function (dot) {
        var s = d.series[parseInt(dot.getAttribute("data-s"), 10)];
        dot.setAttribute("cx", d.xs[i]);
        dot.setAttribute("cy", s.ys[i]);
        dot.style.opacity = 1;
        if (s.ys[i] < top) { top = s.ys[i]; }
      });

      var html = '<div class="t">' + d.labels[i] + "</div>";
      d.series.forEach(function (s) {
        html += '<div class="row"><span class="sw" style="background:' + s.color + '"></span>' +
                "<span>" + s.name + '</span><span class="v">' + s.values[i] + d.unit + "</span></div>";
      });
      tip.innerHTML = html;
      tip.style.left = (d.xs[i] / d.vbW * 100) + "%";
      tip.style.top  = (top / d.vbH * 100) + "%";
      tip.style.opacity = 1;
    }

    function hide() {
      line.style.opacity = 0;
      dots.forEach(function (dot) { dot.style.opacity = 0; });
      tip.style.opacity = 0;
    }

    hit.addEventListener("mousemove", function (e) { show(nearest(e.clientX)); });
    hit.addEventListener("mouseleave", hide);
    hit.addEventListener("touchmove", function (e) {
      if (e.touches.length) { show(nearest(e.touches[0].clientX)); }
    }, { passive: true });
    hit.addEventListener("touchend", hide);
  });
})();
'@
}

function New-PMHtmlReport {
    param(
        [Parameter(Mandatory)][object[]]$Results,
        [Parameter(Mandatory)][object]$Meta
    )

    $cfg  = $Meta.Config
    $date = Format-PMDateTime -Date $Meta.GeneratedAt


    $sb = New-Object System.Text.StringBuilder

    # ---------- document head ----------
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="th">')
    [void]$sb.AppendLine('<head>')
    [void]$sb.AppendLine('<meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$sb.AppendLine('<title>' + (ConvertTo-PMHtmlText ((Get-PMText -Key 'ui.reportTitle').Th + ' - ' + $Meta.Hostname)) + '</title>')
    [void]$sb.AppendLine('<style>' + (Get-PMReportCss) + '</style>')
    [void]$sb.AppendLine('</head><body>')

    [void]$sb.AppendLine('<div class="toolbar">' +
        '<button class="btn" onclick="document.body.classList.toggle(''show-en'')">' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.toggleEn').Th) + '</button> ' +
        '<button class="btn" onclick="window.print()">' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.printButton').Th) + '</button></div>')

    [void]$sb.AppendLine('<div class="sheet">')

    # ---------- header ----------
    [void]$sb.AppendLine('<div class="masthead">')
    [void]$sb.AppendLine('<div class="org">' + (Get-PMBiBlock -Th ([string]$cfg.Organization.NameTh) -En ([string]$cfg.Organization.NameEn)) + '</div>')
    [void]$sb.AppendLine('<h1>' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.reportTitle').Th) + '</h1>')
    [void]$sb.AppendLine('<div class="sub">' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.reportSubtitle').Th) +
        '<span class="en"> &mdash; ' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.reportTitle').En) + '</span></div>')
    [void]$sb.AppendLine('</div>')

    [void]$sb.AppendLine('<div class="metagrid">')
    $metaRows = @(@{ K = 'ui.hostname'; Th = $Meta.Hostname; En = '' })
    if ([string]$cfg.Report.SystemNameTh) { $metaRows += @{ K = 'ui.systemName'; Th = [string]$cfg.Report.SystemNameTh; En = [string]$cfg.Report.SystemNameEn } }
    if ([string]$cfg.Organization.DepartmentTh) { $metaRows += @{ K = 'ui.department'; Th = [string]$cfg.Organization.DepartmentTh; En = [string]$cfg.Organization.DepartmentEn } }
    $metaRows += @{ K = 'ui.checkDate'; Th = $date.Th; En = $date.En }
    if ([string]$cfg.Report.PreparedBy) { $metaRows += @{ K = 'ui.preparedBy'; Th = [string]$cfg.Report.PreparedBy; En = '' } }
    foreach ($m in $metaRows) {
        $label = Get-PMText -Key $m.K
        [void]$sb.AppendLine('<div><span class="k">' + (ConvertTo-PMHtmlText $label.Th) + '</span><span class="v">' + (Get-PMBiBlock -Th $m.Th -En $m.En) + '</span></div>')
    }
    [void]$sb.AppendLine('</div>')

    # Reference-only items (Report.BriefChecks) count as INFO and go last.
    $main  = @($Results | Where-Object { -not (Test-PMBriefCheck -Id $_.Id) })
    $brief = @($Results | Where-Object { Test-PMBriefCheck -Id $_.Id })
    $counts = @{ OK = 0; WARN = 0; CRIT = 0; INFO = 0; ERROR = 0 }
    foreach ($r in $Results) { $counts[(Get-PMReportStatus -Result $r)]++ }

    function H2([string]$key) {
        $h = Get-PMText -Key $key
        return '<h2>' + (ConvertTo-PMHtmlText $h.Th) + '<span class="en">' + (ConvertTo-PMHtmlText $h.En) + '</span></h2>'
    }

    # ---------- 1. summary ----------
    $total = $Results.Count
    if ($counts.CRIT + $counts.ERROR -gt 0) { $verdict = Get-PMText -Key 'ui.overall.crit' -Values @(($counts.CRIT + $counts.ERROR), $counts.WARN, $total) }
    elseif ($counts.WARN -gt 0)             { $verdict = Get-PMText -Key 'ui.overall.warn' -Values @($counts.WARN, $total) }
    else                                    { $verdict = Get-PMText -Key 'ui.overall.ok' -Values @($total) }
    $countLine = Get-PMText -Key 'gov.countLine' -Values @($total, $counts.OK, $counts.WARN, $counts.CRIT, $counts.ERROR, $counts.INFO)

    [void]$sb.AppendLine('<section>' + (H2 'ui.sec.summary'))
    [void]$sb.AppendLine('<p>' + (ConvertTo-PMHtmlText $verdict.Th) + '<span class="en"><br>' + (ConvertTo-PMHtmlText $verdict.En) + '</span></p>')
    [void]$sb.AppendLine('<p class="note">' + (ConvertTo-PMHtmlText $countLine.Th) + '</p>')
    if (-not $Meta.IsAdmin) {
        [void]$sb.AppendLine('<p class="notice">' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.notAdminWarning').Th) + '</p>')
    }
    [void]$sb.Append('<div class="tablewrap"><table><thead><tr>')
    foreach ($k in @('gov.col.no', 'gov.col.topic', 'gov.col.result', 'gov.col.note')) {
        $c = Get-PMText -Key $k
        [void]$sb.Append('<th' + $(if ($k -eq 'gov.col.no' -or $k -eq 'gov.col.result') { ' class="ctr"' } else { '' }) + '>' + (ConvertTo-PMHtmlText $c.Th) + '<span class="en">' + (ConvertTo-PMHtmlText $c.En) + '</span></th>')
    }
    [void]$sb.AppendLine('</tr></thead><tbody>')
    $n = 0
    foreach ($r in @($main + $brief)) {
        $n++
        [void]$sb.AppendLine('<tr><td class="no">' + $n + '</td><td><a href="#chk-' + $r.Id + '">' + (Get-PMBiBlock -Th $r.TitleTh -En $r.TitleEn) + '</a></td>' +
            '<td class="ctr">' + (Get-PMStatusBadge -Status (Get-PMReportStatus -Result $r)) + '</td>' +
            '<td>' + (Get-PMBiBlock -Th $r.SummaryTh -En $r.SummaryEn) + '</td></tr>')
    }
    [void]$sb.AppendLine('</tbody></table></div></section>')

    # ---------- 2. what to do (main items only, repeats folded) ----------
    $groups = @()
    foreach ($r in $main) {
        $fs = @($r.Findings | Where-Object { $_ -and @('CRIT', 'ERROR', 'WARN') -contains [string]$_.Severity })
        foreach ($g in ($fs | Group-Object Severity)) {
            $more = if ($g.Count -gt 1) { Get-PMText -Key 'gov.sameMore' -Values @($g.Count - 1) } else { $null }
            $groups += [pscustomobject]@{
                Rank = $Script:PMSeverityRank[$g.Name]; Sev = $g.Name; Id = $r.Id; Title = $r.TitleTh
                Th = [string]$g.Group[0].Th + $(if ($more) { ' ' + $more.Th } else { '' })
                En = [string]$g.Group[0].En + $(if ($more) { ' ' + $more.En } else { '' })
            }
        }
    }
    $groups = @($groups | Sort-Object Rank)
    [void]$sb.AppendLine('<section>' + (H2 'ui.sec.todo'))
    if ($groups.Count -eq 0) {
        [void]$sb.AppendLine('<p>' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.recoNone').Th) + '</p>')
    }
    else {
        [void]$sb.Append('<div class="tablewrap"><table><thead><tr>')
        foreach ($k in @('gov.col.no', 'gov.col.topic', 'gov.col.issue', 'gov.col.urgency')) {
            [void]$sb.Append('<th' + $(if ($k -eq 'gov.col.issue' -or $k -eq 'gov.col.topic') { '' } else { ' class="ctr"' }) + '>' + (ConvertTo-PMHtmlText (Get-PMText -Key $k).Th) + '</th>')
        }
        [void]$sb.AppendLine('</tr></thead><tbody>')
        for ($i = 0; $i -lt $groups.Count; $i++) {
            $g = $groups[$i]
            [void]$sb.AppendLine('<tr><td class="no">' + ($i + 1) + '</td>' +
                '<td><a href="#chk-' + $g.Id + '">' + (ConvertTo-PMHtmlText $g.Title) + '</a></td>' +
                '<td>' + (ConvertTo-PMHtmlText $g.Th) + '<span class="en"><br>' + (ConvertTo-PMHtmlText $g.En) + '</span></td>' +
                '<td class="ctr"><span class="st st-' + $g.Sev + '">' + (ConvertTo-PMHtmlText (Get-PMText -Key "gov.urgency.$($g.Sev)").Th) + '</span></td></tr>')
        }
        [void]$sb.AppendLine('</tbody></table></div>')
    }
    [void]$sb.AppendLine('</section>')

    # ---------- 3. details: problems show their table, normal items fold it ----------
    [void]$sb.AppendLine('<section>' + (H2 'ui.sec.detail'))
    $n = 0
    foreach ($r in $main) {
        $n++
        [void]$sb.AppendLine('<h3 class="anchor" id="chk-' + $r.Id + '">3.' + $n + ' ' + (ConvertTo-PMHtmlText $r.TitleTh) + ' : ' + (Get-PMStatusBadge -Status $r.Status) +
            '<span class="en">' + (ConvertTo-PMHtmlText $r.TitleEn) + '</span></h3>')
        if ($r.SummaryTh) { [void]$sb.AppendLine('<p>' + (ConvertTo-PMHtmlText $r.SummaryTh) + '<span class="en"><br>' + (ConvertTo-PMHtmlText $r.SummaryEn) + '</span></p>') }
        if ($r.Chart) { [void]$sb.Append((New-PMChartHtml -Result $r)) }
        $nRows = @($r.Rows).Count
        if ($nRows -eq 0) { continue }
        $table = Get-PMResultTable -Result $r
        if (@('CRIT', 'ERROR', 'WARN') -contains [string]$r.Status) { [void]$sb.AppendLine($table) }
        else {
            [void]$sb.AppendLine('<details><summary>' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.showRows' -Values @($nRows)).Th) + '</summary>' + $table + '</details>')
        }
    }
    [void]$sb.AppendLine('</section>')

    # ---------- 4. reference only: summary line + a short sample ----------
    if ($brief.Count -gt 0) {
        $maxRows = [int](Get-PMSetting -Path 'GovDoc.MaxDetailRows' -Default 5)
        [void]$sb.AppendLine('<section>' + (H2 'ui.sec.ref'))
        [void]$sb.AppendLine('<p class="note">' + (ConvertTo-PMHtmlText (Get-PMText -Key 'ui.refNote').Th) + '</p>')
        $n = 0
        foreach ($r in $brief) {
            $n++
            [void]$sb.AppendLine('<h3 class="anchor" id="chk-' + $r.Id + '">4.' + $n + ' ' + (ConvertTo-PMHtmlText $r.TitleTh) +
                '<span class="en">' + (ConvertTo-PMHtmlText $r.TitleEn) + '</span></h3>')
            if ($r.SummaryTh) { [void]$sb.AppendLine('<p>' + (ConvertTo-PMHtmlText $r.SummaryTh) + '<span class="en"><br>' + (ConvertTo-PMHtmlText $r.SummaryEn) + '</span></p>') }
            $rows = @($r.Rows)
            if ($rows.Count -eq 0 -or -not $r.Columns) { continue }
            $sample = [pscustomobject]@{ Columns = $r.Columns; Rows = @($rows | Select-Object -First $maxRows) }
            $label = if ($rows.Count -gt $maxRows) { Get-PMText -Key 'ui.showSample' -Values @($maxRows, $rows.Count) } else { Get-PMText -Key 'ui.showRows' -Values @($rows.Count) }
            [void]$sb.AppendLine('<details><summary>' + (ConvertTo-PMHtmlText $label.Th) + '</summary>' + (Get-PMResultTable -Result $sample) + '</details>')
        }
        [void]$sb.AppendLine('</section>')
    }
    # ---------- footer ----------
    $foot = Get-PMText -Key 'ui.generatedFooter' -Values @($Meta.ToolVersion, $date.Th, $Meta.DurationSec)
    $footEn = Get-PMText -Key 'ui.generatedFooter' -Values @($Meta.ToolVersion, $date.En, $Meta.DurationSec)
    [void]$sb.AppendLine('<footer>' + (ConvertTo-PMHtmlText $foot.Th) +
        '<span class="en">' + (ConvertTo-PMHtmlText $footEn.En) + '</span></footer>')

    [void]$sb.AppendLine('</div>')

    # Only emitted when the report actually contains a chart, so a run without
    # sampling data stays a pure static document.
    $hasChart = @($Results | Where-Object { $_.Chart }).Count -gt 0
    if ($hasChart) { [void]$sb.AppendLine('<script>' + (Get-PMChartScript) + '</script>') }

    [void]$sb.AppendLine('<script>window.addEventListener("beforeprint",function(){var d=document.querySelectorAll("details");for(var i=0;i<d.length;i++){d[i].open=true}});</script>')
    [void]$sb.AppendLine('</body></html>')
    return $sb.ToString()
}

# Prints an HTML report to PDF with headless Edge (or Chrome). No new
# dependency: Edge ships with Windows 10/11 and Server 2025 (not by default
# on Server 2016-2022). A throwaway --user-data-dir stops an already-open
# Edge from swallowing the job, and the browser can exit 0 without writing
# anything, so the file itself is what gets checked.
function Export-PMHtmlPdf {
    param(
        [Parameter(Mandatory)][string]$HtmlPath,
        [Parameter(Mandatory)][string]$PdfPath,
        [int]$TimeoutSec = 90
    )
    $appPath = $null
    try { $appPath = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe' -ErrorAction Stop).'(default)' } catch { }
    $exe = @(
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
        $appPath,
        "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
        "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
        "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe"
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
    if (-not $exe) { throw 'Microsoft Edge / Google Chrome not found - install Edge, or export from a PC with Microsoft Word.' }

    $html = (Resolve-Path -LiteralPath $HtmlPath).Path
    $PdfPath = [IO.Path]::GetFullPath($PdfPath)
    if (Test-Path -LiteralPath $PdfPath) { Remove-Item -LiteralPath $PdfPath -Force }
    $prof = Join-Path $env:TEMP ('pmpdf_' + [guid]::NewGuid().ToString('N'))
    $argList = @('--headless', '--disable-gpu', '--no-first-run', '--disable-extensions', '--no-pdf-header-footer',
        "--user-data-dir=`"$prof`"", "--print-to-pdf=`"$PdfPath`"", ([Uri]$html).AbsoluteUri)
    try {
        $p = Start-Process -FilePath $exe -ArgumentList $argList -PassThru -WindowStyle Hidden
        if (-not $p.WaitForExit($TimeoutSec * 1000)) { try { $p.Kill() } catch { } }
        $deadline = (Get-Date).AddSeconds(10)
        while (-not (Test-Path -LiteralPath $PdfPath) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
    }
    finally { Remove-Item -LiteralPath $prof -Recurse -Force -ErrorAction SilentlyContinue }
    if (-not (Test-Path -LiteralPath $PdfPath) -or (Get-Item -LiteralPath $PdfPath).Length -lt 1024) { throw "PDF was not created: $PdfPath" }
    return Get-Item -LiteralPath $PdfPath
}
