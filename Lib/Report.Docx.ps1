# =====================================================================
#  PMtools - Report.Docx.ps1
#  Renders the check results as a Thai government-style document
#  (Bantuek Khwam cover memo + attached report) through Word COM, and saves
#  it as .docx (editable) and/or .pdf (Word's own PDF export, identical).
#
#  ASCII-only, same rule as every other .ps1 here - see Core.ps1. Every
#  visible string comes from Config\i18n.json (gov.* keys) via Get-PMText;
#  header/signer values come from settings.json GovDoc.*.
#
#  Layout follows the Regulation of the Office of the Prime Minister on
#  Correspondence Work B.E. 2526 and its printing manual: A4, margins
#  top 2.5 / bottom 2 / left 3 / right 2 cm, TH Sarabun 16pt body,
#  memo title 29pt, header labels 20pt, first-line indent 2.5cm,
#  page numbers "- n -" top-centre from page 2.
#
#  Thai digits (GovDoc.ThaiDigits) are applied to this file's own wording
#  (headings, counts, dates, numbering, page numbers) - never to values a
#  check produced (IPs, KB numbers, product versions) where a converted
#  digit would be wrong.
#
#  Word COM findings carried over from the earlier renderer (all found by
#  driving Word, not from documentation):
#   - Thai is a Complex Script: a font must be set on NameAscii, NameOther
#     and NameBi; NameFarEast throws without the East Asian pack.
#   - Built-in styles are fetched by negative wdBuiltinStyle index, not by
#     name, so a non-English Word UI still works.
#   - Passing a Nullable<T> into a COM setter throws InvalidCast with real
#     data behind it; 0 is used as "unset" instead.
#   - A new paragraph inherits the previous one's direct formatting, so
#     every paragraph here resets format before applying its own.
# =====================================================================

function Get-PMWordColor {
    param([Parameter(Mandatory)][int]$R, [Parameter(Mandatory)][int]$G, [Parameter(Mandatory)][int]$B)
    return $R + ($G * 256) + ($B * 65536)   # COM RGB() is BGR-packed
}

function ConvertTo-PMWordPoints {
    param([Parameter(Mandatory)][double]$Cm)
    return [math]::Round($Cm * 28.3465, 1)
}

# Thai is a Complex Script: Word sizes/bolds it through SizeBi/BoldBi, and
# plain Size/Bold only touch Latin runs (found when a 29pt title came out
# 15pt in the PDF). Set both, always.
function Set-PMFont {
    param([Parameter(Mandatory)]$Font, [double]$Size = 0, $Bold = $null)
    if ($Size) { $Font.Size = $Size; $Font.SizeBi = $Size }
    if ($null -ne $Bold) { $v = [int][bool]$Bold * -1; $Font.Bold = $v; $Font.BoldBi = $v }
}

function Set-PMWordStyleFont {
    param([Parameter(Mandatory)]$Style, [Parameter(Mandatory)][string]$Name, [double]$Size)
    $Style.Font.NameAscii = $Name
    try { $Style.Font.NameFarEast = $Name } catch { }
    $Style.Font.NameOther = $Name
    $Style.Font.NameBi    = $Name
    if ($Size) { Set-PMFont $Style.Font -Size $Size }
    $Style.Font.Color = 0
}

# First installed font of the preferred list. ponytail: no size rescale for
# the non-Sarabun fallbacks; the text just runs a little larger.
function Get-PMGovFont {
    param([string]$Preferred)
    try {
        Add-Type -AssemblyName System.Drawing
        $have = (New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }
        foreach ($f in @($Preferred, 'TH Sarabun New', 'TH SarabunPSK', 'Leelawadee UI', 'Tahoma')) {
            if ($f -and $have -contains $f) {
                if ($f -ne $Preferred) { Write-Warning "PMtools: font '$Preferred' is not installed; using '$f'." }
                return $f
            }
        }
    } catch { }
    return $Preferred
}

# Appends one paragraph and returns its range (covering the text). Direct
# formatting is reset first so nothing leaks from the paragraph before.
#   Align: 0 left, 1 centre, 2 right, 3 justify, 9 Thai distributed
#   Parts: optional list of @{Text;Bold;Size} for mixed formatting in one line
function Add-PMGovPara {
    param(
        [Parameter(Mandatory)]$Doc,
        [string]$Text = '',
        [object[]]$Parts,
        [int]$Style = -1,
        [double]$Size = 0,
        [switch]$Bold,
        [int]$Align = 0,
        [double]$FirstIndentCm = 0,
        [double]$LeftIndentCm = 0,
        [double]$SpaceBefore = 0,
        [double[]]$TabsCm = @(),
        [switch]$KeepWithNext
    )
    $r = $Doc.Content; $r.Collapse(0) | Out-Null
    $r.InsertParagraphAfter()
    $r = $Doc.Content; $r.Collapse(0) | Out-Null
    $r.Style = $Style
    $r.ParagraphFormat.Reset()
    $r.Font.Reset()
    $pf = $r.ParagraphFormat
    $pf.Alignment = $Align
    if ($FirstIndentCm) { $pf.FirstLineIndent = ConvertTo-PMWordPoints $FirstIndentCm }
    if ($LeftIndentCm)  { $pf.LeftIndent = ConvertTo-PMWordPoints $LeftIndentCm }
    if ($SpaceBefore)   { $pf.SpaceBefore = $SpaceBefore }
    if ($KeepWithNext)  { $pf.KeepWithNext = -1 }
    foreach ($t in $TabsCm) { $pf.TabStops.Add((ConvertTo-PMWordPoints $t)) | Out-Null }

    if ($Parts) { $Text = ($Parts | ForEach-Object { [string]$_.Text }) -join '' }
    $r.Text = $Text
    if ($Size -ne 0) { Set-PMFont $r.Font -Size $Size }
    if ($Bold) { Set-PMFont $r.Font -Bold $true }   # else keep the style's own (headings are bold)

    if ($Parts) {
        $pos = $r.Start
        foreach ($p in $Parts) {
            $len = ([string]$p.Text).Length
            $sub = $Doc.Range($pos, $pos + $len)
            if ($p.Size) { Set-PMFont $sub.Font -Size $p.Size }
            Set-PMFont $sub.Font -Bold ([bool]$p.Bold)
            $pos += $len
        }
    }
    return $r
}

# Plain grid table from string rows. Widths in cm (null = autofit to page).
function Add-PMGovTable {
    param(
        [Parameter(Mandatory)]$Doc,
        [Parameter(Mandatory)][AllowEmptyString()][string[]]$Headers,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows,
        [double[]]$WidthsCm,
        [int[]]$CenterCols = @(),
        [double]$Size = 14
    )
    $r = $Doc.Content; $r.Collapse(0) | Out-Null
    $r.InsertParagraphAfter()
    $r = $Doc.Content; $r.Collapse(0) | Out-Null
    $r.Style = -1; $r.ParagraphFormat.Reset(); $r.Font.Reset()

    # One text insert + ConvertToTable instead of one COM call per cell (that
    # took ~60s for a normal report). Tabs/newlines inside values would split
    # cells, so they become spaces; [char]11 (Word line break) is kept.
    $nC = $Headers.Count
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add((($Headers | ForEach-Object { ([string]$_) -replace '[\t\r\n]+', ' ' }) -join "`t"))
    foreach ($row in $Rows) {
        $cells = @($row)
        $lines.Add(((0..($nC - 1)) | ForEach-Object { ([string]$cells[$_]) -replace '[\t\r\n]+', ' ' }) -join "`t")
    }
    $r.Text = $lines -join "`r"
    $t = $r.ConvertToTable(1, $lines.Count, $nC)   # wdSeparateByTabs
    $t.Borders.Enable = -1
    Set-PMFont $t.Range.Font -Size $Size
    $t.Range.ParagraphFormat.SpaceBefore = 0
    $t.TopPadding = 1; $t.BottomPadding = 1; $t.LeftPadding = 4; $t.RightPadding = 4
    $t.Rows.AllowBreakAcrossPages = 0

    $hdr = $t.Rows.Item(1)
    Set-PMFont $hdr.Range.Font -Bold $true
    $hdr.Range.ParagraphFormat.Alignment = 1
    $hdr.Shading.BackgroundPatternColor = Get-PMWordColor 217 217 217
    $hdr.HeadingFormat = -1

    foreach ($c in $CenterCols) {
        for ($i = 2; $i -le $lines.Count; $i++) { $t.Cell($i, $c + 1).Range.ParagraphFormat.Alignment = 1 }
    }

    if ($WidthsCm) {
        for ($c = 0; $c -lt $nC; $c++) { $t.Columns.Item($c + 1).Width = ConvertTo-PMWordPoints $WidthsCm[$c] }
    }
    else {
        $t.AutoFitBehavior(1)   # wdAutoFitContent
        $t.AutoFitBehavior(2)   # wdAutoFitWindow
    }
    return $t
}

function New-PMDocxReport {
    param(
        [Parameter(Mandatory)][object[]]$Results,
        [Parameter(Mandatory)][object]$Meta,
        [string]$Path,      # .docx to write (optional)
        [string]$PdfPath    # .pdf to write (optional)
    )
    if (-not $Path -and -not $PdfPath) { throw 'New-PMDocxReport: give -Path and/or -PdfPath.' }

    $cfg = $Meta.Config
    function GS([string]$k, $d = '') { $v = Get-PMSetting -Path "GovDoc.$k" -Default $d; if ($null -eq $v) { $d } else { $v } }
    $thaiDigits = [bool](GS 'ThaiDigits' $true)
    function TD([string]$s) { if ($thaiDigits) { ConvertTo-PMThaiDigit $s } else { $s } }
    function TX([string]$k, [object[]]$v) { (Get-PMText -Key $k -Values $v).Th }
    $dots = '....................................................'

    $font     = Get-PMGovFont -Preferred ([string](GS 'FontName' 'TH Sarabun New'))
    $maxRows  = [int](GS 'MaxDetailRows' 5)
    $host_    = [string]$Meta.Hostname
    $genAt    = [datetime]$Meta.GeneratedAt
    $dateTh   = Format-PMThaiDate -Date $genAt -ThaiDigits:$thaiDigits

    $agency = [string](GS 'Agency')
    if (-not $agency) { $agency = (@([string]$cfg.Organization.NameTh, [string]$cfg.Organization.DepartmentTh) | Where-Object { $_ }) -join ' ' }
    $subject = [string](GS 'Subject')
    if (-not $subject) { $subject = TX 'gov.subjectDefault' @($host_) }
    $sysName = [string]$cfg.Report.SystemNameTh
    $sysPart = if ($sysName) { TX 'gov.systemSuffix' @($sysName) } else { '' }

    $counts = @{ OK = 0; WARN = 0; CRIT = 0; INFO = 0; ERROR = 0 }
    foreach ($res in $Results) { $counts[(Get-PMReportStatus -Result $res)]++ }   # brief items count as INFO
    $verdictKey = if ($counts.CRIT + $counts.ERROR -gt 0) { 'crit' } elseif ($counts.WARN -gt 0) { 'warn' } else { 'ok' }

    $szBody = 16; $szTable = 14
    $word = $null; $doc = $null
    try {
        try { $word = New-Object -ComObject Word.Application }
        catch { throw "Microsoft Word could not be started (Word must be installed): $($_.Exception.Message)" }
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Add()

        # ---------- page setup ----------
        $ps = $doc.PageSetup
        $ps.PaperSize    = 7   # wdPaperA4
        $ps.TopMargin    = ConvertTo-PMWordPoints 2.5
        $ps.BottomMargin = ConvertTo-PMWordPoints 2
        $ps.LeftMargin   = ConvertTo-PMWordPoints 3
        $ps.RightMargin  = ConvertTo-PMWordPoints 2
        $ps.HeaderDistance = ConvertTo-PMWordPoints 1.2
        $ps.DifferentFirstPageHeaderFooter = -1

        $normal = $doc.Styles.Item(-1)
        Set-PMWordStyleFont -Style $normal -Name $font -Size $szBody
        $normal.ParagraphFormat.SpaceBefore = 0
        $normal.ParagraphFormat.SpaceAfter  = 0
        $normal.ParagraphFormat.LineSpacingRule = 0   # single
        foreach ($h in @(@(-2, 18), @(-3, 16))) {
            $st = $doc.Styles.Item($h[0])
            Set-PMWordStyleFont -Style $st -Name $font -Size $h[1]
            Set-PMFont $st.Font -Bold $true
            $st.ParagraphFormat.SpaceBefore = 12
            $st.ParagraphFormat.SpaceAfter  = 3
            $st.ParagraphFormat.LeftIndent = 0
        }
        foreach ($hf in @(-32, -33)) { try { Set-PMWordStyleFont -Style $doc.Styles.Item($hf) -Name $font -Size $szBody } catch { } }

        # page number "- n -" top centre, pages 2+ (first page header stays empty)
        $hr = $doc.Sections.Item(1).Headers.Item(1).Range   # wdHeaderFooterPrimary
        $hr.Text = '-  -'
        $hr.ParagraphFormat.Alignment = 1
        $at = $hr.Duplicate; $at.SetRange($hr.Start + 2, $hr.Start + 2)
        $fieldCode = if ($thaiDigits) { 'PAGE \* ThaiArabic' } else { 'PAGE' }
        $at.Fields.Add($at, -1, $fieldCode, $false) | Out-Null

        # ---------- ????????????? ----------
        $title = TX 'gov.memoTitle'
        $logo  = [string](GS 'LogoPath')
        $first = $doc.Paragraphs.Item(1).Range
        $first.Style = -1
        if ($logo -and (Test-Path -LiteralPath $logo)) {
            $first.ParagraphFormat.TabStops.Add((ConvertTo-PMWordPoints 8), 1) | Out-Null   # centre tab
            $first.Text = "`t" + $title
            Set-PMFont $first.Font -Size 29 -Bold $true
            $pic = $doc.InlineShapes.AddPicture((Resolve-Path -LiteralPath $logo).Path, $false, $true, $doc.Range($first.Start, $first.Start))
            $pic.LockAspectRatio = -1
            $pic.Height = ConvertTo-PMWordPoints 1.5
        }
        else {
            $first.Text = $title
            Set-PMFont $first.Font -Size 29 -Bold $true
            $first.ParagraphFormat.Alignment = 1
        }

        $lbl = 20
        function Val([string]$v) { if ($v) { $v } else { $dots } }
        Add-PMGovPara -Doc $doc -SpaceBefore 6 -Parts @(
            @{ Text = (TX 'gov.agency') + '  '; Bold = $true; Size = $lbl },
            @{ Text = (Val $agency) }) | Out-Null
        Add-PMGovPara -Doc $doc -TabsCm @(8) -Parts @(
            @{ Text = (TX 'gov.docNo') + '  '; Bold = $true; Size = $lbl },
            @{ Text = (Val (TD ([string](GS 'DocNumber')))) + "`t" },
            @{ Text = (TX 'gov.date') + '  '; Bold = $true; Size = $lbl },
            @{ Text = $dateTh }) | Out-Null
        Add-PMGovPara -Doc $doc -Parts @(
            @{ Text = (TX 'gov.subject') + '  '; Bold = $true; Size = $lbl },
            @{ Text = $subject }) | Out-Null
        Add-PMGovPara -Doc $doc -SpaceBefore 12 -Text ((TX 'gov.to') + '  ' + (Val ([string](GS 'To')))) | Out-Null
        Add-PMGovPara -Doc $doc -SpaceBefore 6 -Text (TD (TX 'gov.attachment')) | Out-Null

        $p1 = TX 'gov.para1' @($agency, $host_, $sysPart, $dateTh, (TD ([string]$Results.Count)))
        $p2 = TX 'gov.para2' @((TD ([string]$counts.OK)), (TD ([string]$counts.WARN)), (TD ([string]$counts.CRIT)), (TD ([string]$counts.ERROR)), (TX "gov.verdict.$verdictKey"))
        foreach ($p in @($p1, $p2, (TX 'gov.para3'))) {
            Add-PMGovPara -Doc $doc -Text $p -Align 9 -FirstIndentCm 2.5 -SpaceBefore 6 | Out-Null
        }

        # signature (memo): centred block on the right half
        Add-PMGovPara -Doc $doc -Text '' | Out-Null
        Add-PMGovPara -Doc $doc -Text '' | Out-Null
        $signer = [string](GS 'SignerName'); if (-not $signer) { $signer = [string]$cfg.Report.PreparedBy }
        foreach ($line in @((TX 'gov.signLine'), ('(' + (Val $signer) + ')'), ((TX 'gov.position') + ' ' + (Val ([string](GS 'SignerPosition')))))) {
            Add-PMGovPara -Doc $doc -Text $line -Align 1 -LeftIndentCm 7 | Out-Null
        }

        # ---------- attached report ----------
        $r = $doc.Content; $r.Collapse(0) | Out-Null
        $r.InsertBreak(7)   # wdPageBreak
        Add-PMGovPara -Doc $doc -Text (TX 'gov.reportTitle') -Align 1 -Size 20 -Bold | Out-Null
        Add-PMGovPara -Doc $doc -Text (TX 'gov.reportSub' @($host_, $dateTh)) -Align 1 | Out-Null
        if ($agency) { Add-PMGovPara -Doc $doc -Text $agency -Align 1 | Out-Null }

        # 1. summary
        Add-PMGovPara -Doc $doc -Style (-2) -Text (TD (TX 'gov.sec.summary')) -KeepWithNext | Out-Null
        $rows = @()
        for ($i = 0; $i -lt $Results.Count; $i++) {
            $res = $Results[$i]
            $rows += , @((TD ([string]($i + 1))), $res.TitleTh, (TX "gov.status.$(Get-PMReportStatus -Result $res)"), $res.SummaryTh)
        }
        $tbl = Add-PMGovTable -Doc $doc -Headers @((TX 'gov.col.no'), (TX 'gov.col.topic'), (TX 'gov.col.result'), (TX 'gov.col.note')) `
            -Rows $rows -WidthsCm @(1.4, 4.8, 2.6, 7.2) -CenterCols @(0, 2) -Size $szTable
        for ($i = 0; $i -lt $Results.Count; $i++) {
            if ((Get-PMReportStatus -Result $Results[$i]) -in @('WARN', 'CRIT', 'ERROR')) { Set-PMFont $tbl.Cell($i + 2, 3).Range.Font -Bold $true }
        }
        Add-PMGovPara -Doc $doc -SpaceBefore 6 -Text (TD (TX 'gov.countLine' @($Results.Count, $counts.OK, $counts.WARN, $counts.CRIT, $counts.ERROR, $counts.INFO))) | Out-Null
        if (-not $Meta.IsAdmin) { Add-PMGovPara -Doc $doc -Size $szTable -Text (TX 'ui.notAdminWarning') | Out-Null }

        # 2. details: summary line per item; table only for flagged rows (and SYSTEM)
        Add-PMGovPara -Doc $doc -Style (-2) -Text (TD (TX 'gov.sec.detail')) -KeepWithNext | Out-Null
        for ($i = 0; $i -lt $Results.Count; $i++) {
            $res = $Results[$i]
            Add-PMGovPara -Doc $doc -Style (-3) -KeepWithNext -Text ((TD "2.$($i + 1) ") + $res.TitleTh + ' : ' + (TX "gov.status.$(Get-PMReportStatus -Result $res)")) | Out-Null
            if ($res.SummaryTh) { Add-PMGovPara -Doc $doc -Text $res.SummaryTh -Align 9 -FirstIndentCm 1.25 | Out-Null }

            if (Test-PMBriefCheck -Id $res.Id) { continue }   # reference only: summary line, no table
            $cols = @($res.Columns)
            if ($cols.Count -eq 0) { continue }
            $all = @($res.Rows | Where-Object { $null -ne $_ })
            $pick = if ($res.Id -eq 'SYSTEM') { $all } else { @($all | Where-Object { [string]$_._RowStatus -in @('WARN', 'CRIT', 'ERROR') }) }
            if ($pick.Count -eq 0) { continue }
            $limit = if ($res.Id -eq 'SYSTEM') { $pick.Count } else { $maxRows }
            $shown = @($pick | Select-Object -First $limit)

            $hdrs = @($cols | ForEach-Object { [string]$_.Th })
            $data = @()
            foreach ($row in $shown) { $data += , @($cols | ForEach-Object { [string]$row.($_.Key) }) }
            $size = if ($cols.Count -gt 5) { 12 } else { $szTable }
            Add-PMGovTable -Doc $doc -Headers $hdrs -Rows $data -Size $size | Out-Null
            if ($pick.Count -gt $limit) {
                Add-PMGovPara -Doc $doc -Size $szTable -Text (TD (TX 'gov.moreRows' @($pick.Count - $limit))) | Out-Null
            }
        }

        # 3. recommendations: one row per (item, severity), repeats folded
        Add-PMGovPara -Doc $doc -Style (-2) -Text (TD (TX 'gov.sec.reco')) -KeepWithNext | Out-Null
        $rank = @{ CRIT = 0; ERROR = 1; WARN = 2 }
        $groups = @()
        foreach ($res in @($Results | Where-Object { -not (Test-PMBriefCheck -Id $_.Id) })) {
            $fs = @($res.Findings | Where-Object { $_ -and $rank.ContainsKey([string]$_.Severity) })
            foreach ($g in ($fs | Group-Object Severity)) {
                $text = [string]$g.Group[0].Th
                if ($g.Count -gt 1) { $text += ' ' + (TD (TX 'gov.sameMore' @($g.Count - 1))) }
                $groups += [pscustomobject]@{ Rank = $rank[$g.Name]; Sev = $g.Name; Title = $res.TitleTh; Text = $text }
            }
        }
        $groups = @($groups | Sort-Object Rank)
        if ($groups.Count -eq 0) {
            Add-PMGovPara -Doc $doc -Text (TX 'gov.recoNone') -FirstIndentCm 1.25 | Out-Null
        }
        else {
            $rows = @()
            for ($i = 0; $i -lt $groups.Count; $i++) {
                $g = $groups[$i]
                $rows += , @((TD ([string]($i + 1))), $g.Title, $g.Text, (TD (TX "gov.urgency.$($g.Sev)")))
            }
            Add-PMGovTable -Doc $doc -Headers @((TX 'gov.col.no'), (TX 'gov.col.topic'), (TX 'gov.col.issue'), (TX 'gov.col.urgency')) `
                -Rows $rows -WidthsCm @(1.4, 3.6, 8.4, 2.6) -CenterCols @(0, 3) -Size $szTable | Out-Null
        }

        # signatures: prepared by / approved by, side by side, borderless
        Add-PMGovPara -Doc $doc -Text '' | Out-Null
        $approver = [string](GS 'ApproverName')
        $r = $doc.Content; $r.Collapse(0) | Out-Null
        $r.InsertParagraphAfter()
        $r = $doc.Content; $r.Collapse(0) | Out-Null
        $r.Style = -1; $r.ParagraphFormat.Reset(); $r.Font.Reset()
        $sig = $doc.Tables.Add($r, 1, 2)
        $sig.Borders.Enable = 0
        $sig.Rows.AllowBreakAcrossPages = 0
        $cellText = @(
            @((TX 'gov.signLine'), ('(' + (Val $signer) + ')'), ((TX 'gov.position') + ' ' + (Val ([string](GS 'SignerPosition')))), (TX 'gov.signPrepared')),
            @((TX 'gov.signLine'), ('(' + (Val $approver) + ')'), ((TX 'gov.position') + ' ' + (Val ([string](GS 'ApproverPosition')))), (TX 'gov.signApproved')))
        for ($c = 0; $c -lt 2; $c++) { $sig.Cell(1, $c + 1).Range.Text = $cellText[$c] -join "`r" }
        $sig.Range.ParagraphFormat.Alignment = 1
        Set-PMFont $sig.Range.Font -Size $szBody

        Add-PMGovPara -Doc $doc -SpaceBefore 18 -Size 12 -Text (TX 'gov.footer' @($Meta.ToolVersion)) | Out-Null

        foreach ($out in @($Path, $PdfPath)) {
            if (-not $out) { continue }
            $dir = Split-Path -Parent $out
            if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        }
        if ($Path) {
            # Embed fonts (full, not subset) so the .docx stays editable on a PC without TH Sarabun.
            $doc.EmbedTrueTypeFonts = -1
            $doc.SaveSubsetFonts = 0
            $doc.SaveAs([ref]$Path, [ref]16)   # wdFormatDocumentDefault
        }
        if ($PdfPath) { $doc.ExportAsFixedFormat($PdfPath, 17) }   # wdExportFormatPDF
    }
    finally {
        if ($doc)  { $doc.Close([ref]0); [Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null }
        if ($word) { $word.Quit(); [Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
