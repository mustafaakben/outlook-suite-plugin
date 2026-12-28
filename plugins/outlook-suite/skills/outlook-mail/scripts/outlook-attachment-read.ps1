[CmdletBinding()]
param(
    [string]$EntryID = "",
    [string]$StoreID = "",
    [int]$Index = 0,
    [int]$Days = 7,
    [int]$AttachmentIndex = 0,
    [string]$FilePath = "",
    [int]$MaxChars = 8000,
    [int]$MaxRows = 200,
    [int]$TimeoutSec = 90,
    [switch]$IncludeInline,
    [switch]$Json
)

# Outlook Attachment Read: the TEXT of an email's attachments (or of a local file), so an agent
# can triage, summarize or prep a meeting without saving and opening files by hand. Read-only.
#
#   .docx .xlsx .pptx     read straight from the file's XML: no Office app is started (fast)
#   .pdf .doc .rtf .odt   Word, hidden, read-only, macros forced off
#   .xls  / .ppt          Excel / PowerPoint, the same way
#   .msg                  the attached email's headers and body, through Outlook
#   .txt .csv .md .html … read directly (HTML tags stripped)
# Images, archives and other binaries are listed as not readable. Each attachment is copied to
# a private temp folder that is deleted afterwards. Text is cut at -MaxChars (0 = no limit);
# spreadsheets at -MaxRows rows per sheet. An Office read that hangs is ended after -TimeoutSec.
#
# Usage: .\outlook-attachment-read.ps1 -EntryID "00000000..."                 # every attachment
#        .\outlook-attachment-read.ps1 -EntryID "00000000..." -AttachmentIndex 2 -MaxChars 0
#        .\outlook-attachment-read.ps1 -FilePath "C:\Users\me\Dropbox\proposal.docx"
#        .\outlook-attachment-read.ps1 -Index 1 -Json                          # newest Inbox email

. "$PSScriptRoot\_common.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

$PR_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
$PR_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
$TextExt = @(".txt", ".csv", ".tsv", ".md", ".json", ".xml", ".log", ".ics", ".vcf", ".htm", ".html", ".yaml", ".yml", ".py", ".r", ".ps1", ".sql", ".tex", ".bib")
$WordExt = @(".pdf", ".doc", ".docm", ".rtf", ".odt", ".dot", ".dotx", ".wpd")

# ---------------------------------------------------------------------------
# Office Open XML (no Office needed)
# ---------------------------------------------------------------------------

function Read-ZipEntry($Zip, [string]$Name) {
    $e = $Zip.GetEntry($Name)
    if (-not $e) { return $null }
    $sr = New-Object System.IO.StreamReader($e.Open())
    try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}

# Text of a WordprocessingML or DrawingML part: <t> runs, a tab per <tab>/<tc> end, a line per <p>/<br>.
function ConvertFrom-OoxmlText([string]$Xml) {
    if (-not $Xml) { return "" }
    $sb = New-Object System.Text.StringBuilder
    $settings = New-Object System.Xml.XmlReaderSettings; $settings.DtdProcessing = "Prohibit"
    $r = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($Xml)), $settings)
    $inText = $false; $fallback = -1   # depth of an mc:Fallback, which repeats the text box next to it
    $cellStart = New-Object System.Collections.Generic.Stack[int]
    try {
        while ($r.Read()) {
            if ($fallback -ge 0) { if ($r.NodeType -eq "EndElement" -and $r.Depth -eq $fallback) { $fallback = -1 }; continue }
            if ($r.NodeType -eq "Element" -and $r.LocalName -eq "Fallback" -and -not $r.IsEmptyElement) { $fallback = $r.Depth; continue }
            switch ($r.NodeType) {
                "Element" {
                    switch ($r.LocalName) {
                        "t" { $inText = -not $r.IsEmptyElement }
                        "tc" { if (-not $r.IsEmptyElement) { $cellStart.Push($sb.Length) } else { [void]$sb.Append("`t") } }
                        "tab" { [void]$sb.Append("`t") }
                        "br" { [void]$sb.Append("`n") }
                        "cr" { [void]$sb.Append("`n") }
                    }
                }
                "Text" { if ($inText) { [void]$sb.Append($r.Value) } }
                "SignificantWhitespace" { if ($inText) { [void]$sb.Append($r.Value) } }
                "Whitespace" { if ($inText) { [void]$sb.Append($r.Value) } }
                "EndElement" {
                    # A table cell ends its last paragraph with a tab instead of a line;
                    # a row ends its last cell with a line.
                    switch ($r.LocalName) {
                        "t" { $inText = $false }
                        "p" { [void]$sb.Append("`n") }
                        "tc" {
                            $start = if ($cellStart.Count) { $cellStart.Pop() } else { 0 }
                            while ($sb.Length -gt $start -and $sb[$sb.Length - 1] -eq "`n") { [void]$sb.Remove($sb.Length - 1, 1) }
                            [void]$sb.Append("`t")
                        }
                        "tr" { while ($sb.Length -and $sb[$sb.Length - 1] -eq "`t") { [void]$sb.Remove($sb.Length - 1, 1) }; [void]$sb.Append("`n") }
                    }
                }
            }
        }
    }
    finally { $r.Dispose() }
    return ($sb.ToString() -replace "[ \t]+`n", "`n" -replace "`n{3,}", "`n`n").Trim()
}

function Read-Docx([string]$File) {
    $z = [System.IO.Compression.ZipFile]::OpenRead($File)
    try {
        $parts = @("word/document.xml") + @($z.Entries | Where-Object { $_.FullName -match '^word/(footnotes|endnotes)\.xml$' } | ForEach-Object { $_.FullName })
        return (@($parts | ForEach-Object { ConvertFrom-OoxmlText (Read-ZipEntry $z $_) } | Where-Object { $_ }) -join "`n`n")
    }
    finally { $z.Dispose() }
}

function Read-Pptx([string]$File) {
    $z = [System.IO.Compression.ZipFile]::OpenRead($File)
    try {
        $num = { [int]([regex]::Match($_.FullName, '(\d+)\.xml$').Groups[1].Value) }
        $slides = @($z.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\d+\.xml$' } | Sort-Object $num)
        $out = foreach ($s in $slides) {
            $n = [int]([regex]::Match($s.FullName, '(\d+)\.xml$').Groups[1].Value)
            $text = ConvertFrom-OoxmlText (Read-ZipEntry $z $s.FullName)
            # The slide's own link names its notes page; the two numbers often differ.
            $notes = ""
            $relXml = Read-ZipEntry $z "ppt/slides/_rels/slide$n.xml.rels"
            $link = if ($relXml) { @(([xml]$relXml).Relationships.Relationship | Where-Object { $_.Type -like "*/notesSlide" })[0] } else { $null }
            if ($link) { $notes = ConvertFrom-OoxmlText (Read-ZipEntry $z ("ppt/notesSlides/" + ($link.Target -split '/')[-1])) }
            # Notes pages carry the slide number as a text box; drop number-only lines.
            $notes = ($notes -replace '(?m)^\s*\d+\s*$', '').Trim()
            "--- Slide $n ---`n$text$(if ($notes) { "`n[Notes] $notes" })"
        }
        return ($out -join "`n`n")
    }
    finally { $z.Dispose() }
}

# Column letters (A, AB) of a cell reference -> 0-based index.
function Get-ColumnIndex([string]$Ref) {
    $letters = [regex]::Match($Ref, '^[A-Z]+').Value; $n = 0
    foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
    return [Math]::Max($n - 1, 0)
}

# Which cell styles show a date or time (style index -> $true), from xl/styles.xml. Elapsed-time
# formats like [h]:mm are not dates and keep their number.
function Get-DateStyles([string]$StylesXml) {
    $dates = @{}
    if (-not $StylesXml) { return $dates }
    $x = [xml]$StylesXml; $custom = @{}
    foreach ($f in $x.SelectNodes("//*[local-name()='numFmts']/*[local-name()='numFmt']")) { $custom[[int]$f.numFmtId] = [string]$f.formatCode }
    $i = 0
    foreach ($xf in $x.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']")) {
        $id = [int]$xf.numFmtId
        if ($custom.ContainsKey($id)) {
            $code = $custom[$id]
            $plain = $code -replace '"[^"]*"', '' -replace '\\.', '' -replace '\[[^\]]*\]', '' -replace '_.', ''
            if ($code -notmatch '(?i)\[(h+|m+|s+)\]' -and $plain -match '(?i)[ymdhs]' -and $plain -notmatch '(?i)general') { $dates[$i] = $true }
        }
        elseif (($id -ge 14 -and $id -le 22) -or ($id -ge 27 -and $id -le 36) -or $id -in 45, 47 -or ($id -ge 50 -and $id -le 58)) { $dates[$i] = $true }
        $i++
    }
    return $dates
}

# Excel date number -> text: a date, a date and time, or a time alone.
function Format-ExcelDate([string]$Value, [bool]$From1904) {
    $n = 0.0
    if (-not [double]::TryParse($Value, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $Value }
    if ($n -lt 0 -or $n -gt 2958465) { return $Value }
    if ($From1904 -and $n -ge 1) { $n += 1462 }
    $d = [datetime]::FromOADate([Math]::Round($n * 86400) / 86400)   # to the second
    $time = if ($d.Second) { "HH:mm:ss" } else { "HH:mm" }
    if ($n -lt 1) { return $d.ToString($time) }
    return $d.ToString($(if ($n -eq [Math]::Floor($n)) { "yyyy-MM-dd" } else { "yyyy-MM-dd $time" }))
}

function Read-Xlsx([string]$File, [int]$RowLimit) {
    $z = [System.IO.Compression.ZipFile]::OpenRead($File)
    try {
        $shared = New-Object System.Collections.Generic.List[string]
        $ssXml = Read-ZipEntry $z "xl/sharedStrings.xml"
        if ($ssXml) { foreach ($si in ([xml]$ssXml).sst.si) { $shared.Add((@($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "")) } }
        $wb = [xml](Read-ZipEntry $z "xl/workbook.xml")
        $rels = [xml](Read-ZipEntry $z "xl/_rels/workbook.xml.rels")
        $dateStyles = Get-DateStyles (Read-ZipEntry $z "xl/styles.xml")
        $from1904 = [string]$wb.workbook.workbookPr.date1904 -in "1", "true"
        $target = @{}; foreach ($rel in $rels.Relationships.Relationship) { $target[$rel.Id] = $rel.Target }
        $rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $out = foreach ($sheet in $wb.workbook.sheets.sheet) {
            $t = $target[$sheet.GetAttribute("id", $rNs)]
            if (-not $t) { continue }
            $path = if ($t.StartsWith("/")) { $t.TrimStart("/") } else { "xl/" + $t }
            $sx = Read-ZipEntry $z $path
            if (-not $sx) { continue }
            $rowsText = New-Object System.Collections.Generic.List[string]; $total = 0
            foreach ($row in @(([xml]$sx).worksheet.sheetData.row)) {
                if (-not $row -or -not $row.c) { continue }   # rows without cells are not content
                $total++
                if ($rowsText.Count -ge $RowLimit) { continue }
                $cells = @{}; $max = -1
                foreach ($c in @($row.c)) {
                    if (-not $c) { continue }
                    $i = if ($c.r) { Get-ColumnIndex $c.r } else { $max + 1 }
                    $v = switch ($c.t) {
                        "s" { $shared[[int]$c.v] }
                        "inlineStr" { (@($c.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "") }
                        "b" { if ($c.v -eq "1") { "TRUE" } else { "FALSE" } }
                        default { if ($c.v -and $c.s -and $dateStyles.ContainsKey([int]$c.s) -and $c.t -in $null, "", "n") { Format-ExcelDate $c.v $from1904 } else { [string]$c.v } }
                    }
                    $cells[$i] = $v; if ($i -gt $max) { $max = $i }
                }
                if ($max -lt 0) { continue }
                $rowsText.Add((@(0..$max | ForEach-Object { [string]$cells[$_] }) -join "`t").TrimEnd("`t"))
            }
            $more = if ($total -gt $rowsText.Count) { "`n[... $($total - $rowsText.Count) more rows; raise -MaxRows]" } else { "" }
            "--- Sheet: $($sheet.name) ($total rows) ---`n$($rowsText -join "`n")$more"
        }
        return ($out -join "`n`n")
    }
    finally { $z.Dispose() }
}

# ---------------------------------------------------------------------------
# Office apps (legacy formats and PDF): hidden, read-only, macros off. Each read gets a
# watchdog that ends the Office process this script started if it hangs (a hidden dialog
# would otherwise block forever). An Office app that was already running (PowerPoint is
# single-instance) is never quit; only the opened file is closed. The same goes for one the user
# opened meanwhile, and for ours when the user has opened a file in it (it then has a document
# window on screen; ours never does).
# ---------------------------------------------------------------------------

# Defines Test-DocumentWindow <pid>: true when that Office process shows a document window (Word,
# Excel or PowerPoint frame, Protected View included). A dialog alone does not count. Kept as text
# because the watchdog runs it in its own process.
$DocumentWindowTest = @'
Add-Type -Namespace OutlookSuite -Name Win -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title); [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);'
function Test-DocumentWindow([int]$Id) {
    foreach ($cls in 'OpusApp', 'XLMAIN', 'PPTFrameClass') {
        $h = [IntPtr]::Zero
        while (($h = [OutlookSuite.Win]::FindWindowEx([IntPtr]::Zero, $h, $cls, [NullString]::Value)) -ne [IntPtr]::Zero) {
            $owner = [uint32]0; [void][OutlookSuite.Win]::GetWindowThreadProcessId($h, [ref]$owner)
            if ($owner -eq $Id -and [OutlookSuite.Win]::IsWindowVisible($h)) { return $true }
        }
    }
    return $false
}
'@

function Invoke-OfficeApp([string]$ProgId, [string]$ProcessName, [scriptblock]$Body) {
    if (-not ("OutlookSuite.Win" -as [type])) { . ([scriptblock]::Create($DocumentWindowTest)) }
    else { . ([scriptblock]::Create(($DocumentWindowTest -replace '(?m)^Add-Type .*$', ''))) }   # warm host: the type is loaded already
    # One start at a time, so two reads that begin together can each tell which process is theirs.
    $start = New-Object System.Threading.Mutex($false, "Local\outlook-suite-office-start"); $starting = $false
    try {
        try { $starting = $start.WaitOne(30000) } catch [System.Threading.AbandonedMutexException] { $starting = $true }
        $before = @(Get-Process $ProcessName -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        $app = New-Object -ComObject $ProgId
        # Ours = new since then AND started for automation; a window the user opened has neither switch.
        $mine = @(Get-Process $ProcessName -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Where-Object {
                (Get-CimInstance Win32_Process -Filter "ProcessId=$($_.Id)" -ErrorAction SilentlyContinue).CommandLine -match '(?i)[/-](Embedding|Automation)\b' })
    }
    finally { if ($starting) { $start.ReleaseMutex() }; $start.Dispose() }
    if ($mine.Count -ne 1) { $mine = @() }   # cannot tell which one is ours: end none
    $dog = $null
    if ($mine.Count -eq 1) {
        $watch = "Start-Sleep $TimeoutSec`n$DocumentWindowTest`nif (-not (Test-DocumentWindow $($mine[0].Id))) { Stop-Process -Id $($mine[0].Id) -Force -ErrorAction SilentlyContinue }"
        $dog = Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile", "-EncodedCommand", ([Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($watch)))
    }
    # Macros off for this read (msoAutomationSecurityForceDisable); the old value goes back after,
    # which matters when the app was already running (PowerPoint is single-instance).
    $oldSecurity = $null; try { $oldSecurity = $app.AutomationSecurity } catch { }
    try { $app.AutomationSecurity = 3; return (& $Body $app) }
    catch {
        if ($mine.Count -and -not (Get-Process -Id $mine[0].Id -ErrorAction SilentlyContinue)) { throw "$ProcessName did not finish within $TimeoutSec s (raise -TimeoutSec)." }
        throw
    }
    finally {
        if ($null -ne $oldSecurity) { try { $app.AutomationSecurity = $oldSecurity } catch { } }
        # Files still open in our copy were opened by the user: show it and leave it to them.
        # Protected View files are in no document list, so they are counted apart. A count that cannot
        # be read (busy, or an open dialog) says nothing: then only a window on screen decides.
        $open = 0
        try {
            $files = switch ($ProcessName) { "WINWORD" { $app.Documents.Count } "EXCEL" { $app.Workbooks.Count } default { $app.Presentations.Count } }
            $open = [int]$files + [int]$app.ProtectedViewWindows.Count
        } catch { }
        if ($mine.Count -and ($open -gt 0 -or (Test-DocumentWindow $mine[0].Id))) {
            $mine = @()
            try { $app.DisplayAlerts = $(if ($ProcessName -eq "EXCEL") { $true } else { -1 }) } catch { }
            try { $app.Visible = $(if ($ProcessName -eq "POWERPNT") { -1 } else { $true }) } catch { }
        }
        if ($mine.Count) { try { $app.Quit() } catch { } }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
        if ($dog) { Stop-Process -Id $dog.Id -Force -ErrorAction SilentlyContinue }
        # An app this script started must not linger (Excel can, while COM references drain).
        if ($mine.Count) {
            $p = Get-Process -Id $mine[0].Id -ErrorAction SilentlyContinue
            if ($p -and -not $p.WaitForExit(2000) -and -not (Test-DocumentWindow $p.Id)) { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue }
        }
    }
}

function Read-WithWord([string]$File) {
    $isPdf = [System.IO.Path]::GetExtension($File) -eq ".pdf"
    # One PDF at a time. The wait comes before Word starts, so it does not use up the read's own time.
    $gate = New-Object System.Threading.Mutex($false, "Local\outlook-suite-word-pdf"); $held = $false
    try {
        if ($isPdf) {
            try { $held = $gate.WaitOne(($TimeoutSec + 15) * 1000) } catch [System.Threading.AbandonedMutexException] { $held = $true }
            if (-not $held) { throw "another PDF is still being read" }
        }
        Read-InWord $File $isPdf
    }
    finally { if ($held) { $gate.ReleaseMutex() }; $gate.Dispose() }
}

function Read-InWord([string]$File, [bool]$IsPdf) {
    Invoke-OfficeApp "Word.Application" "WINWORD" {
        param($w)
        $w.Visible = $false; $w.DisplayAlerts = 0
        # Word asks before converting a PDF even with alerts off (tested: without this a PDF
        # hangs until the watchdog). Turn that one prompt off for this open only and put the
        # user's setting back. One read at a time does this, and the user's value is kept in a
        # small file meanwhile, so a read that was killed mid-open is put right by the next one.
        $key = "HKCU:\Software\Microsoft\Office\$($w.Version)\Word\Options"; $name = "DisableConvertPdfWarning"
        $old = $null; $changed = $false; $kept = Join-Path $env:LOCALAPPDATA "outlook-suite\word-pdf-warning.txt"
        try {
            if ($IsPdf) {
                if (Test-Path -LiteralPath $kept) { $old = ([IO.File]::ReadAllText($kept)).Trim() }
                else {
                    $old = [string](Get-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue).$name
                    [void][IO.Directory]::CreateDirectory((Split-Path $kept)); [IO.File]::WriteAllText($kept, $old)
                }
                $changed = $true
                if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
                Set-ItemProperty -Path $key -Name $name -Value 1 -Type DWord
            }
            # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, ..., Visible = 12th).
            # A dummy password makes a protected file fail at once instead of waiting on a prompt.
            $m = [Type]::Missing
            $doc = $w.Documents.Open($File, $false, $true, $false, "x", $m, $m, $m, $m, $m, $m, $false)
        }
        finally {
            if ($changed) {
                if ($old -match '^\d+$') { Set-ItemProperty -Path $key -Name $name -Value ([int]$old) -Type DWord } else { Remove-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue }
                Remove-Item -LiteralPath $kept -ErrorAction SilentlyContinue
            }
        }
        try { [string]$doc.Content.Text } finally { $doc.Close(0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
    }
}

function Read-WithExcel([string]$File, [int]$RowLimit) {
    Invoke-OfficeApp "Excel.Application" "EXCEL" {
        param($x)
        $x.Visible = $false; $x.DisplayAlerts = $false
        $wb = $x.Workbooks.Open($File, 0, $true, [Type]::Missing, "x")   # UpdateLinks 0, ReadOnly, dummy password (no prompt)
        try {
            $out = foreach ($ws in $wb.Worksheets) {
                $ur = $ws.UsedRange; $rows = [Math]::Min($ur.Rows.Count, $RowLimit); $cols = $ur.Columns.Count
                $lines = for ($r = 1; $r -le $rows; $r++) { (@(for ($c = 1; $c -le $cols; $c++) { [string]$ur.Cells.Item($r, $c).Text }) -join "`t").TrimEnd("`t") }
                $more = if ($ur.Rows.Count -gt $rows) { "`n[... $($ur.Rows.Count - $rows) more rows; raise -MaxRows]" } else { "" }
                "--- Sheet: $($ws.Name) ($($ur.Rows.Count) rows) ---`n$($lines -join "`n")$more"
            }
            $out -join "`n`n"
        }
        finally { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
    }
}

function Read-WithPowerPoint([string]$File) {
    Invoke-OfficeApp "PowerPoint.Application" "POWERPNT" {
        param($p)
        $pres = $p.Presentations.Open($File, -1, 0, 0)   # ReadOnly, not Untitled, no window
        try {
            $out = foreach ($s in $pres.Slides) {
                $texts = foreach ($sh in $s.Shapes) { if ($sh.HasTextFrame -and $sh.TextFrame.HasText) { $sh.TextFrame.TextRange.Text } }
                "--- Slide $($s.SlideIndex) ---`n$(($texts -join "`n").Trim())"
            }
            $out -join "`n`n"
        }
        finally { $pres.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
    }
}

function Read-Msg([string]$File) {
    if (-not $Namespace) { $null = Connect-Outlook }
    $m = $Namespace.OpenSharedItem($File)
    try {
        $head = @("Subject: $($m.Subject)")
        try { $head += "From: $($m.SenderName) <$($m.SenderEmailAddress)>"; $head += "Date: $(Format-MailDate $m.SentOn)"; $head += "To: $($m.To)" } catch { }
        return ($head -join "`n") + "`n`n" + [string]$m.Body
    }
    finally {
        # olDiscard, then let go so Outlook releases its lock on the .msg file.
        try { $m.Close(1) } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($m) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# Text file: UTF-8 (or whatever its byte-order mark says); older Excel and Windows files that are
# not valid UTF-8 are read as Windows-1252, so accents survive.
function Read-TextFile([string]$File) {
    $bytes = [System.IO.File]::ReadAllBytes($File)
    try { [void](New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch {
        $marked = $bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF))
        if (-not $marked) { return [System.Text.Encoding]::GetEncoding(1252).GetString($bytes) }
    }
    return [System.IO.File]::ReadAllText($File)
}

function ConvertFrom-HtmlText([string]$Html) {
    $t = $Html -replace '(?is)<(script|style)[^>]*>.*?</\1>', '' -replace '(?i)<br\s*/?>|</(p|div|li|tr|h\d)>', "`n" -replace '<[^>]+>', ''
    return ([System.Net.WebUtility]::HtmlDecode($t) -replace "[ \t]+`n", "`n" -replace "`n{3,}", "`n`n").Trim()
}

# One file -> @{ Text; Method } or @{ Error }.
function Read-DocumentText([string]$File) {
    $ext = [System.IO.Path]::GetExtension($File).ToLowerInvariant()
    try {
        switch -Regex ($ext) {
            '^\.(docx|docm|dotx)$' { return @{ Text = Read-Docx $File; Method = "OOXML" } }
            '^\.(pptx|pptm)$' { return @{ Text = Read-Pptx $File; Method = "OOXML" } }
            '^\.(xlsx|xlsm)$' { return @{ Text = Read-Xlsx $File $MaxRows; Method = "OOXML" } }
            '^\.msg$' { return @{ Text = Read-Msg $File; Method = "Outlook" } }
            '^\.(xls|xlsb)$' { return @{ Text = Read-WithExcel $File $MaxRows; Method = "Excel" } }
            '^\.(ppt|pps|ppsx)$' { return @{ Text = Read-WithPowerPoint $File; Method = "PowerPoint" } }
        }
        if ($WordExt -contains $ext) { return @{ Text = Read-WithWord $File; Method = "Word" } }
        if ($TextExt -contains $ext) {
            $raw = Read-TextFile $File
            if ($ext -in ".htm", ".html") { $raw = ConvertFrom-HtmlText $raw }
            return @{ Text = $raw; Method = "Text" }
        }
        return @{ Error = "not readable as text ($ext)" }
    }
    catch { return @{ Error = "could not read: $($_.Exception.Message.Split("`n")[0])" } }
}

function Limit-Text([string]$Text) {
    $t = ($Text -replace "`r`n?", "`n" -replace [char]7, "" -replace [char]12, "`n").Trim()
    if ($MaxChars -gt 0 -and $t.Length -gt $MaxChars) { return @{ Text = $t.Substring(0, $MaxChars); Truncated = $true; Chars = $t.Length } }
    return @{ Text = $t; Truncated = $false; Chars = $t.Length }
}

# ---------------------------------------------------------------------------

try {
    $results = New-Object System.Collections.Generic.List[object]
    $header = $null
    # Every file is read from its own copy under a fresh temp path: the original is never locked,
    # and Word's "it caused a serious error last time" prompt (keyed by path) cannot block a read.
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("outlook-suite-read-" + [guid]::NewGuid().ToString("N"))
    if ($FilePath) {
        $full = (Resolve-Path -LiteralPath $FilePath -ErrorAction Stop).ProviderPath
        New-Item -ItemType Directory -Path $tmp | Out-Null
        try {
            $copy = Join-Path $tmp ("1-" + [System.IO.Path]::GetFileName($full))
            Copy-Item -LiteralPath $full -Destination $copy
            $res = Read-DocumentText $copy
        }
        finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
        if ($res.Error -and -not $Json) { Stop-WithError "$([System.IO.Path]::GetFileName($full)): $($res.Error)" }
        $rec = [ordered]@{ Index = 1; FileName = [System.IO.Path]::GetFileName($full); SizeKB = [math]::Round((Get-Item -LiteralPath $full).Length / 1KB, 1); Method = $res.Method; Error = $res.Error; Chars = 0; Truncated = $false; Text = "" }
        if (-not $res.Error) { $l = Limit-Text $res.Text; $rec.Text = $l.Text; $rec.Chars = $l.Chars; $rec.Truncated = $l.Truncated }
        $results.Add($rec)
        $header = [ordered]@{ File = $full }
    }
    else {
        $null = Connect-Outlook
        $email = Get-OutlookItem -Namespace $Namespace -EntryID $EntryID -StoreID $StoreID -Index $Index -Days $Days
        $html = ""; try { $html = $email.HTMLBody } catch { }
        $count = $email.Attachments.Count
        if ($AttachmentIndex -gt $count) { Stop-WithError "Attachment index $AttachmentIndex is out of range; the email has $count attachment(s)." }
        New-Item -ItemType Directory -Path $tmp | Out-Null
        try {
            for ($i = 1; $i -le $count; $i++) {
                if ($AttachmentIndex -gt 0 -and $i -ne $AttachmentIndex) { continue }
                $att = $email.Attachments.Item($i)
                $cid = $null; $hidden = $false
                try { $cid = $att.PropertyAccessor.GetProperty($PR_CONTENT_ID) } catch { }
                try { $hidden = [bool]$att.PropertyAccessor.GetProperty($PR_HIDDEN) } catch { }
                $inline = $hidden -or ($cid -and $html -match [regex]::Escape("cid:$cid"))
                if ($inline -and -not $IncludeInline -and $AttachmentIndex -eq 0) { continue }
                $rec = [ordered]@{ Index = $i; FileName = [string]$att.FileName; SizeKB = [math]::Round($att.Size / 1KB, 1); Method = $null; Error = $null; Chars = 0; Truncated = $false; Text = "" }
                if ($att.Type -ne 1) {
                    # 5 = embedded Outlook item, 6 = OLE object; only by-value files can be saved.
                    if ($att.Type -eq 5) { if ($rec.FileName -notmatch '\.msg$') { $rec.FileName = "$($rec.FileName).msg" } } else { $rec.Error = "not a file attachment (type $($att.Type))"; $results.Add($rec); continue }
                }
                $safe = ($rec.FileName -replace '[\\/:*?"<>|]', '_'); if (-not $safe) { $safe = "attachment$i" }
                $file = Join-Path $tmp ("$i-" + $safe)
                try { $att.SaveAsFile($file) } catch { $rec.Error = "could not be saved: $($_.Exception.Message.Split("`n")[0])"; $results.Add($rec); continue }
                $res = Read-DocumentText $file
                $rec.Method = $res.Method; $rec.Error = $res.Error
                if (-not $res.Error) { $l = Limit-Text $res.Text; $rec.Text = $l.Text; $rec.Chars = $l.Chars; $rec.Truncated = $l.Truncated }
                $results.Add($rec)
            }
        }
        finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
        $header = [ordered]@{ EntryID = $email.EntryID; Subject = $email.Subject; From = (Get-SenderSmtp $email); Date = Format-MailDateIso $email.ReceivedTime }
    }

    if ($Json) {
        $o = $header; $o.MaxChars = $MaxChars; $o.Attachments = $results.ToArray()
        Write-Json $o
        if ($FilePath -and $results[0].Error) { exit 1 }
        exit 0
    }

    Write-Host "=== ATTACHMENT TEXT ===" -ForegroundColor Cyan
    if ($FilePath) { Write-Host "File: $($header.File)" }
    else {
        Write-Host "EntryID: $($header.EntryID)"
        Write-Host "Subject: $($header.Subject)" -ForegroundColor Yellow
        Write-Host "From: $($header.From)"
        Write-Host "Date: $(Format-MailDate $email.ReceivedTime)"
    }
    if ($results.Count -eq 0) { Write-Host "No file attachments$(if (-not $IncludeInline) { ' (inline images skipped; add -IncludeInline)' })." -ForegroundColor Gray; exit 0 }
    foreach ($r in $results) {
        Write-Host ""
        Write-Host "--- [$($r.Index)] $($r.FileName) ($($r.SizeKB) KB)$(if ($r.Method) { ", via $($r.Method)" }) ---" -ForegroundColor Cyan
        if ($r.Error) { Write-Host "  ($($r.Error))" -ForegroundColor DarkGray; continue }
        if (-not $r.Text) { Write-Host "  (no text found; it may be a scan or images only)" -ForegroundColor DarkGray; continue }
        Write-Output $r.Text
        if ($r.Truncated) { Write-Host "[... cut at $MaxChars of $($r.Chars) characters; -MaxChars 0 for all]" -ForegroundColor DarkGray }
    }
}
catch {
    Stop-WithError $_
}
