# =====================================================================
#  Mail Merge Helper for Outlook (classic)  -  personalised mass emails from ANY address you
#  can pick in Outlook's From button (shared mailboxes, aliases...).
#  Needs classic Outlook for Windows (+ Excel only to open .xlsx files).
#  Start it with "Mail Merge Helper for Outlook (classic).bat".
#
#  Sender list = accounts found in your Outlook profile + any address
#  you type yourself (remembered in %APPDATA%\MailMergeHelper\senders.txt).
# =====================================================================

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
# Sharp text on high-resolution / scaled screens (otherwise Windows blurs the window)
Add-Type -TypeDefinition @"
using System; using System.Runtime.InteropServices;
public static class MmfDpi {
    [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr value);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
}
"@
try { [void][MmfDpi]::SetProcessDPIAware() } catch {}
[System.Windows.Forms.Application]::EnableVisualStyles()

$Title = 'Mail Merge Helper for Outlook (classic)'
$DataDir = Join-Path $env:APPDATA 'MailMergeHelper'
# keep addresses saved by the earlier version of the tool
$OldDir = Join-Path $env:APPDATA 'MailMergeFrom'
if ((Test-Path (Join-Path $OldDir 'senders.txt')) -and -not (Test-Path $DataDir)) {
    try { Copy-Item $OldDir $DataDir -Recurse } catch {}
}
$SendersFile = Join-Path $DataDir 'senders.txt'
$DefaultColumns = @('Email', 'FirstName', 'LastName', 'Title', 'Attachment')

function Show-Msg($msg, $icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($msg, $Title, 'OK', $icon)
}

try {
    $ol = New-Object -ComObject Outlook.Application
    $ns = $ol.GetNamespace('MAPI')
} catch {
    Show-Msg ("Could not connect to Outlook.`r`n`r`nThis tool needs classic Outlook for Windows (not the 'new Outlook').`r`n`r`n" + $_.Exception.Message) 'Error'
    exit
}

$script:table    = $null
$script:draftIds = @()
$script:stop     = $false
$script:leftover = $false
$script:colEmail = $null
$script:source   = 'typed / pasted'

$Aliases = @{
    Email      = @('email', 'e-mail', 'mail', 'to', 'courriel')
    From       = @('from', 'sender', 'expediteur')
    CC         = @('cc')
    BCC        = @('bcc', 'cci')
    Attachment = @('attachment', 'attachments', 'attachment path', 'attachments path', 'attachement', 'attachement path', 'piece jointe', 'pj')
}
function Find-Col($key) {
    if (-not $script:table) { return $null }
    foreach ($c in $script:table.Columns) {
        if ($Aliases[$key] -contains $c.ColumnName.Trim()) { return $c.ColumnName }
    }
    return $null
}

# ---------------------------------------------------------------------
#  Sender list (read from Outlook + remembered typed addresses)
# ---------------------------------------------------------------------
function Get-SavedSenders {
    if (Test-Path $SendersFile) { return @(Get-Content $SendersFile | Where-Object { $_.Trim() } | ForEach-Object { $_.Trim() }) }
    return @()
}
function Save-Senders($list) {
    if (-not (Test-Path $DataDir)) { [void](New-Item -ItemType Directory -Path $DataDir) }
    Set-Content -Path $SendersFile -Value ($list | Select-Object -Unique) -Encoding UTF8
}
function Load-Senders {
    $keep = $cmbFrom.Text
    $cmbFrom.Items.Clear()
    $seen = @{}
    foreach ($acc in $ns.Accounts) {
        $a = [string]$acc.SmtpAddress
        if ($a -and -not $seen.ContainsKey($a.ToLower())) { $seen[$a.ToLower()] = 1; [void]$cmbFrom.Items.Add($a) }
    }
    foreach ($a in (Get-SavedSenders)) {
        if (-not $seen.ContainsKey($a.ToLower())) { $seen[$a.ToLower()] = 1; [void]$cmbFrom.Items.Add($a) }
    }
    $cmbFrom.Text = $keep
}
function Remember-Sender([string]$addr) {
    if (-not $addr) { return }
    $list = @(Get-SavedSenders)
    if (-not ($list | Where-Object { $_ -ieq $addr })) { Save-Senders ($list + $addr); Load-Senders; $cmbFrom.Text = $addr }
}
function Forget-Sender([string]$addr) {
    $list = @(Get-SavedSenders | Where-Object { $_ -ine $addr })
    Save-Senders $list
    $cmbFrom.Text = ''
    Load-Senders
}

# ---------------------------------------------------------------------
#  Recipient table (mini sheet)
# ---------------------------------------------------------------------
function New-Table($headers) {
    $dt = New-Object System.Data.DataTable
    $i = 1
    foreach ($h in $headers) {
        $h = ([string]$h).Trim()
        if (-not $h) { $h = "Column$i" }
        $base = $h; $n = 2
        while ($dt.Columns.Contains($h)) { $h = "$base$n"; $n++ }
        [void]$dt.Columns.Add($h, [string])
        $i++
    }
    return , $dt
}

function Bind-Table($dt, [string]$source) {
    $script:table = $dt
    $script:source = $source
    $grid.DataSource = $null
    $grid.DataSource = $script:table
    Update-Info
}

function Get-Rows {
    if (-not $script:table -or -not $script:colEmail) { return @() }
    return @($script:table.Rows | Where-Object {
        $_.RowState -ne [System.Data.DataRowState]::Deleted -and ([string]$_[$script:colEmail]).Trim()
    })
}

function Update-Info {
    $script:colEmail = Find-Col 'Email'
    $tags = ($script:table.Columns | ForEach-Object { '{{' + $_.ColumnName + '}}' }) -join ' '
    if ($script:colEmail) {
        $n = (Get-Rows).Count
        $lblInfo.ForeColor = 'DarkGreen'
        $lblInfo.Text = "$n recipient(s) ($($script:source)).  Placeholders: $tags"
    } else {
        $lblInfo.ForeColor = 'DarkRed'
        $lblInfo.Text = 'No "Email" column: double-click the title of the column holding the addresses and rename it Email.'
    }
    try { Check-Template } catch {}
}

function Load-List([string]$path) {
    $xl = $null; $wb = $null; $vals = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false; $xl.DisplayAlerts = $false
        $wb = $xl.Workbooks.Open($path, 0, $true)
        $vals = $wb.Worksheets.Item(1).UsedRange.Value2
    } finally {
        if ($wb) { $wb.Close($false) }
        if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
        [GC]::Collect()
    }
    if ($vals -isnot [Array]) { throw 'The first sheet needs a header row and at least one recipient.' }

    $r0 = $vals.GetLowerBound(0); $r1 = $vals.GetUpperBound(0)
    $c0 = $vals.GetLowerBound(1); $c1 = $vals.GetUpperBound(1)
    $headers = @(); for ($c = $c0; $c -le $c1; $c++) { $headers += [string]$vals.GetValue($r0, $c) }
    $dt = New-Table $headers
    for ($r = $r0 + 1; $r -le $r1; $r++) {
        $row = $dt.NewRow(); $any = $false
        for ($c = $c0; $c -le $c1; $c++) {
            $v = $vals.GetValue($r, $c)
            $s = if ($null -ne $v) { [string]$v } else { '' }
            if ($s.Trim()) { $any = $true }
            $row[$c - $c0] = $s
        }
        if ($any) { $dt.Rows.Add($row) }
    }
    return , $dt
}

function Get-ClipboardLines {
    $text = [System.Windows.Forms.Clipboard]::GetText()
    if (-not $text) { return , @() }
    $lines = [System.Collections.Generic.List[string]]($text -split "`r?`n")
    while ($lines.Count -gt 0 -and -not $lines[$lines.Count - 1].Trim()) { $lines.RemoveAt($lines.Count - 1) }
    return , $lines.ToArray()
}

# Paste where the first copied row contains the column titles (replaces the sheet)
function Paste-WithHeaders {
    $lines = Get-ClipboardLines
    if ($lines.Count -lt 2) { Show-Msg 'Copy at least a title row and one recipient row (e.g. from Excel), then click again.' 'Warning'; return }
    $dt = New-Table ($lines[0].Split("`t"))
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $cells = $lines[$i].Split("`t")
        if (-not ($cells -join '').Trim()) { continue }
        $row = $dt.NewRow()
        for ($c = 0; $c -lt [Math]::Min($cells.Count, $dt.Columns.Count); $c++) { $row[$c] = $cells[$c].Trim() }
        $dt.Rows.Add($row)
    }
    Bind-Table $dt 'pasted'
}

# Plain Ctrl+V: paste values starting at the selected cell
function Paste-AtCell {
    $lines = Get-ClipboardLines
    if ($lines.Count -eq 0) { return }
    $grid.EndEdit()
    $view = $script:table.DefaultView
    $startRow = if ($grid.CurrentCell) { $grid.CurrentCell.RowIndex } else { 0 }
    $startCol = if ($grid.CurrentCell) { $grid.CurrentCell.ColumnIndex } else { 0 }
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $cells = $lines[$i].Split("`t")
        $r = $startRow + $i
        while ($view.Count -le $r) { $script:table.Rows.Add($script:table.NewRow()) }
        $dataRow = $view[$r].Row
        for ($c = 0; $c -lt $cells.Count; $c++) {
            $col = $startCol + $c
            while ($script:table.Columns.Count -le $col) { [void]$script:table.Columns.Add("Column$($script:table.Columns.Count + 1)", [string]) }
            $dataRow[$col] = $cells[$c].Trim()
        }
    }
    Bind-Table $script:table $script:source
}

function Rename-Column([int]$index) {
    if ($index -lt 0) { return }
    $grid.EndEdit()
    $old = $script:table.Columns[$index].ColumnName
    $new = [Microsoft.VisualBasic.Interaction]::InputBox("New name for column '$old'`r`n(it becomes the placeholder {{NewName}}; name the address column Email):", $Title, $old).Trim()
    if (-not $new -or $new -eq $old) { return }
    if ($script:table.Columns.Contains($new)) { Show-Msg "A column named '$new' already exists." 'Warning'; return }
    $script:table.Columns[$index].ColumnName = $new
    Bind-Table $script:table $script:source
}

# ---------------------------------------------------------------------
#  Template
# ---------------------------------------------------------------------
function Load-Drafts {
    $cmbTmpl.Items.Clear(); $script:draftIds = @()
    $items = $ns.GetDefaultFolder(16).Items      # 16 = Drafts
    $items.Sort('[LastModificationTime]', $true)
    $n = 0
    foreach ($it in $items) {
        if ($it.Class -ne 43) { continue }        # 43 = MailItem
        $subj = if ($it.Subject) { $it.Subject } else { '(no subject)' }
        [void]$cmbTmpl.Items.Add(('{0}    -  {1:dd/MM HH:mm}' -f $subj, $it.LastModificationTime))
        $script:draftIds += $it.EntryID
        $n++; if ($n -ge 100) { break }
    }
    if ($cmbTmpl.Items.Count -gt 0) { $cmbTmpl.SelectedIndex = 0 }
    else { $lblCheck.ForeColor = 'DarkRed'; $lblCheck.Text = 'Your Drafts folder is empty: write your template email in Outlook, save it, then click Refresh.' }
}

function Get-Template {
    if ($cmbTmpl.SelectedIndex -lt 0) { return $null }
    return $ns.GetItemFromID($script:draftIds[$cmbTmpl.SelectedIndex])
}

function Check-Template {
    $lblCheck.Text = ''
    $t = Get-Template
    if (-not $t) { return }
    $used = @([regex]::Matches(($t.Subject + ' ' + $t.Body), '\{\{(.+?)\}\}') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
    if ($used.Count -eq 0) {
        $lblCheck.ForeColor = 'DarkOrange'
        $lblCheck.Text = 'This template has no {{placeholders}}: everyone will get exactly the same text.'
        return
    }
    $problems = @()
    $html = if ($t.BodyFormat -eq 2) { $t.HTMLBody } else { '' }
    $htmlKeys = @([regex]::Matches($html, $PH) | ForEach-Object { Norm $_.Groups[1].Value })
    foreach ($u in $used) {
        if ($script:table -and -not (Find-Column $u)) { $problems += "{{$u}} has no matching column" }
        elseif ($html -and ($t.Subject -notlike "*{{$u}}*") -and -not ($htmlKeys -contains (Norm $u))) { $problems += "{{$u}} could not be found in the email's formatting - retype it in one go" }
    }
    if ($problems.Count) { $lblCheck.ForeColor = 'DarkRed'; $lblCheck.Text = 'Check template: ' + ($problems -join ';  ') }
    else { $lblCheck.ForeColor = 'DarkGreen'; $lblCheck.Text = 'Template OK - uses ' + (($used | ForEach-Object { "{{$_}}" }) -join ' ') }
}

# ---------------------------------------------------------------------
#  Merge & send
# ---------------------------------------------------------------------
# {{First Name}}, {{FirstName}}, {{first_name}} all match the column "First Name"
# Placeholder, tolerant of the hidden formatting Outlook adds (spell-check / language tags), e.g. {{<span class=SpellE>FirstName</span>}}
$PH = '\{(?:<[^>]*>)*\{((?:[^{}<]|<[^>]*>)+?)\}(?:<[^>]*>)*\}'
function Norm([string]$t) { return ($t -replace '<[^>]*>', '' -replace '&nbsp;', '' -replace '[\s_\-]', '').ToLower() }
function Find-Column([string]$placeholder) {
    if (-not $script:table) { return $null }
    $k = Norm $placeholder
    foreach ($c in $script:table.Columns) { if ((Norm $c.ColumnName) -eq $k) { return $c.ColumnName } }
    return $null
}
$script:mergeRow = $null; $script:encode = $false
$Evaluator = [System.Text.RegularExpressions.MatchEvaluator] {
    param($mm)
    $col = Find-Column $mm.Groups[1].Value
    if (-not $col) { return $mm.Value }
    $v = [string]$script:mergeRow[$col]
    if ($script:encode) { return [Net.WebUtility]::HtmlEncode($v) } else { return $v }
}
function Merge-Text([string]$text, [bool]$html) {
    if ([string]::IsNullOrEmpty($text)) { return $text }
    $script:encode = $html
    return [regex]::Replace($text, $PH, $Evaluator)
}

function Replace-Tag([string]$text, [string]$tag, [string]$val) {
    if ([string]::IsNullOrEmpty($text)) { return $text }
    return [regex]::Replace($text, [regex]::Escape($tag), $val.Replace('$', '$$'),
        [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

function Set-Sender($m, [string]$addr) {
    if (-not $addr) { return }
    foreach ($acc in $ns.Accounts) {
        if ($acc.SmtpAddress -ieq $addr) {
            [void]$m.GetType().InvokeMember('SendUsingAccount', [Reflection.BindingFlags]::SetProperty, $null, $m, @($acc))
            return
        }
    }
    $m.SentOnBehalfOfName = $addr
}

function New-MergedMail($tmpl, $row, [string]$from, [string]$testTo) {
    $m = $tmpl.Copy()
    try {
        $isHtml = ($m.BodyFormat -eq 2)
        $subj = $m.Subject
        $body = if ($isHtml) { $m.HTMLBody } else { $m.Body }
        $script:mergeRow = $row
        $subj = Merge-Text $subj $false
        $body = Merge-Text $body $isHtml
        if (($subj + $body) -match $PH) { $script:leftover = $true }
        if ($isHtml) { $m.HTMLBody = $body } else { $m.Body = $body }

        if ($testTo) {
            $m.Subject = '[TEST] ' + $subj
            $m.To = $testTo; $m.CC = ''; $m.BCC = ''
        } else {
            $m.Subject = $subj
            $m.To = ([string]$row[$script:colEmail]).Trim()
            $cc = Find-Col 'CC';   if ($cc)  { $m.CC  = ([string]$row[$cc]).Trim() }
            $bcc = Find-Col 'BCC'; if ($bcc) { $m.BCC = ([string]$row[$bcc]).Trim() }
        }
        $att = Find-Col 'Attachment'
        if ($att) {
            foreach ($p in ([string]$row[$att]).Split(';')) {
                $p = $p.Trim().Trim('"').Trim(); if ($p) { if (-not (Test-Path -LiteralPath $p)) { throw "Attachment not found: $p" }; [void]$m.Attachments.Add($p) }
            }
        }
        $rowFrom = Find-Col 'From'
        if ($rowFrom -and ([string]$row[$rowFrom]).Trim()) { $from = ([string]$row[$rowFrom]).Trim() }
        Set-Sender $m $from
        return $m
    } catch {
        try { $m.Delete() } catch {}
        throw
    }
}

function Set-Busy([bool]$busy) {
    foreach ($b in @($btnTest, $btnDrafts, $btnSend, $btnLoad, $btnPasteH, $btnClear, $btnRefresh, $btnForget, $btnSaveFrom, $cmbFrom, $cmbTmpl, $grid)) { $b.Enabled = -not $busy }
    $btnStop.Enabled = $busy
}
function Log([string]$s) { $txtLog.AppendText($s + "`r`n") }

function Ready-Check {
    $grid.EndEdit()
    try { [void]$grid.BindingContext[$script:table].EndCurrentEdit() } catch {}
    Update-Info
    if (-not $cmbFrom.Text.Trim()) { Show-Msg 'Choose or type the address to send FROM (step 1).' 'Warning'; return $false }
    if (-not (Get-Template)) { Show-Msg 'Choose your template email (step 2).' 'Warning'; return $false }
    if (-not $script:colEmail) { Show-Msg "Your list has no 'Email' column (double-click a column title to rename it)." 'Warning'; return $false }
    if ((Get-Rows).Count -eq 0) { Show-Msg 'No row of your list has an email address.' 'Warning'; return $false }
    return $true
}

function Run-Merge([string]$mode) {
    if (-not (Ready-Check)) { return }
    $from = $cmbFrom.Text.Trim()
    $tmpl = Get-Template
    $rows = Get-Rows

    if ($mode -eq 'test') {
        $to = $txtTest.Text.Trim()
        if (-not $to) { Show-Msg 'Type the address that should receive the test.' 'Warning'; return }
        try {
            $script:leftover = $false
            $m = New-MergedMail $tmpl $rows[0] $from $to
            $m.Send()
            Remember-Sender $from
            Log ("Test sent to $to from $from (data of: " + ([string]$rows[0][$script:colEmail]) + ")")
            $msg = "Test email sent to $to from $from.`r`nCheck your inbox, then use 'Send all'."
            if ($script:leftover) { $msg += "`r`n`r`nWarning: some {{placeholders}} were not replaced." }
            Show-Msg $msg
        } catch { Show-Msg ("Test failed: " + $_.Exception.Message) 'Error' }
        return
    }

    if ($mode -eq 'send') {
        $ok = [System.Windows.Forms.MessageBox]::Show("Send $($rows.Count) emails from $from now?", $Title, 'YesNo', 'Question')
        if ($ok -ne 'Yes') { return }
    }

    $script:stop = $false; $script:leftover = $false
    Set-Busy $true
    $progress.Maximum = [Math]::Max(1, $rows.Count); $progress.Value = 0
    $done = 0; $errors = 0; $i = 0
    foreach ($row in $rows) {
        if ($script:stop) { Log 'Stopped by user.'; break }
        $i++
        $to = ([string]$row[$script:colEmail]).Trim()
        try {
            $m = New-MergedMail $tmpl $row $from $null
            if ($mode -eq 'send') { $m.Send() } else { $m.Save() }
            $done++
        } catch {
            $errors++; Log ("Row $i ($to): " + $_.Exception.Message)
        }
        $progress.Value = $i
        $lblStatus.Text = "$i / $($rows.Count)  -  $to"
        [System.Windows.Forms.Application]::DoEvents()
        if ($mode -eq 'send' -and $i -lt $rows.Count) {
            $until = (Get-Date).AddSeconds([double]$numDelay.Value)
            while ((Get-Date) -lt $until -and -not $script:stop) {
                [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100
            }
        }
    }
    Set-Busy $false
    if ($done -gt 0) { Remember-Sender $from }
    $what = if ($mode -eq 'send') { 'sent' } else { 'saved in your Drafts folder' }
    $summary = "$done email(s) $what."
    if ($errors) { $summary += "  $errors error(s) - see the log." }
    if ($script:leftover) { $summary += "`r`n`r`nWarning: some {{placeholders}} were not replaced." }
    $lblStatus.Text = $summary.Split("`r")[0]
    Log $summary.Replace("`r`n", ' ')
    Show-Msg $summary
}

# ---------------------------------------------------------------------
#  Window  (everything positioned in code, scaled to the screen, no auto-scaling)
# ---------------------------------------------------------------------
$S = 1.0
try { $g = [Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $S = $g.DpiY / 96; $g.Dispose() } catch {}
function P([double]$v) { return [int][Math]::Round($v * $S) }

$form = New-Object System.Windows.Forms.Form
$form.AutoScaleMode = 'None'
$form.Text = $Title
$form.Font = New-Object Drawing.Font('Segoe UI', 9.5)
$form.ClientSize = New-Object Drawing.Size((P 920), (P 740))
$form.MinimumSize = New-Object Drawing.Size((P 780), (P 560))
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'Sizable'
try { $ico = Join-Path $PSScriptRoot 'MailMergeHelper.ico'; if (Test-Path $ico) { $form.Icon = New-Object Drawing.Icon($ico) } } catch {}
$BoldFont = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)

function NewCtl($type, $parent = $form) {
    $c = New-Object $type
    $parent.Controls.Add($c)
    return $c
}
function NewLabel($text, $parent = $form, [switch]$Bold) {
    $l = NewCtl 'System.Windows.Forms.Label' $parent
    $l.Text = $text; $l.AutoEllipsis = $true
    if ($Bold) { $l.Font = $BoldFont }
    return $l
}
function NewButton($text, $parent = $form) {
    $b = NewCtl 'System.Windows.Forms.Button' $parent
    $b.Text = $text
    return $b
}
function Place($c, $x, $y, $w, $h) { $c.SetBounds((P $x), (P $y), (P $w), (P $h)) }

# --- top part ---
$lbl1 = NewLabel '1.  Send FROM' -Bold
$cmbFrom = NewCtl 'System.Windows.Forms.ComboBox'; $cmbFrom.DropDownStyle = 'DropDown'
$btnSaveFrom = NewButton 'Save address'
$btnForget = NewButton 'Remove'
$hint1 = NewLabel 'Type any address you can send from and click Save address (or press Enter) to keep it in the list.'

$lbl2 = NewLabel '2.  Template email' -Bold
$cmbTmpl = NewCtl 'System.Windows.Forms.ComboBox'; $cmbTmpl.DropDownStyle = 'DropDownList'
$btnRefresh = NewButton 'Refresh'
$hint2 = NewLabel 'Write the email in Outlook with placeholders like {{FirstName}}, save it (Ctrl+S) so it goes to Drafts, then pick it here.'
$lblCheck = NewLabel ''

$lbl3 = NewLabel '3.  Recipients' -Bold
$btnLoad = NewButton 'Load Excel / CSV...'
$btnPasteH = NewButton 'Paste'
$btnClear = NewButton 'Clear'
$hint3 = NewLabel 'Type in the sheet, or click a cell and Paste (or Ctrl+V) - values only, no titles. Double-click a column title to rename it. Select a row and press Delete to remove it.'
$lblInfo = NewLabel ''

# --- divider: sheet (top) / send area + log (bottom) ---
$split = NewCtl 'System.Windows.Forms.SplitContainer'
$split.Orientation = 'Horizontal'
$split.SplitterWidth = (P 7)
$split.BackColor = [Drawing.Color]::Silver
$split.Panel1.BackColor = [Drawing.SystemColors]::Control
$split.Panel2.BackColor = [Drawing.SystemColors]::Control
$split.FixedPanel = 'Panel2'

$grid = NewCtl 'System.Windows.Forms.DataGridView' $split.Panel1
$grid.Dock = 'Fill'
$grid.AllowUserToAddRows = $true; $grid.AllowUserToDeleteRows = $true
$grid.RowHeadersWidth = (P 32); $grid.BackgroundColor = 'White'
$grid.AutoSizeColumnsMode = 'Fill'
$grid.SelectionMode = 'CellSelect'
$grid.ColumnHeadersHeightSizeMode = 'AutoSize'
$grid.ShowCellToolTips = $true
$AttachTip = "Full path of the file to attach, for example:`r`nC:\Users\YourName\Documents\file.pdf`r`n`r`nSeveral files: separate them with ;`r`nTip: right-click the file in File Explorer > Copy as path, then paste here."

# --- bottom part (inside the divider's lower panel) ---
$bp = $split.Panel2
$lbl4 = NewLabel '4.  Send' $bp -Bold
$lblTest = NewLabel 'Test address:' $bp
$txtTest = NewCtl 'System.Windows.Forms.TextBox' $bp
try { $txtTest.Text = $ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress } catch {}
$lblSec = NewLabel 'Seconds between emails:' $bp
$numDelay = NewCtl 'System.Windows.Forms.NumericUpDown' $bp
$numDelay.DecimalPlaces = 1; $numDelay.Minimum = 0; $numDelay.Maximum = 60; $numDelay.Increment = 0.5; $numDelay.Value = 2.5
$btnTest = NewButton 'Send me a test' $bp
$btnDrafts = NewButton 'Create drafts only' $bp
$btnSend = NewButton 'Send all' $bp
$btnSend.BackColor = [Drawing.Color]::FromArgb(0, 120, 212); $btnSend.ForeColor = 'White'; $btnSend.Font = $BoldFont
$btnStop = NewButton 'Stop' $bp
$btnStop.Enabled = $false
$progress = NewCtl 'System.Windows.Forms.ProgressBar' $bp
$lblStatus = NewLabel 'Ready.' $bp
$txtLog = NewCtl 'System.Windows.Forms.TextBox' $bp
$txtLog.Multiline = $true; $txtLog.ScrollBars = 'Vertical'; $txtLog.ReadOnly = $true

$BottomFixed = 138   # height (at 100%) of the send area above the log

function Layout-Top {
    $W = $form.ClientSize.Width / $S; $H = $form.ClientSize.Height / $S
    $m = 15; $xL = 180; $R = $W - $m; $bw = 110
    Place $lbl1 $m 18 160 22
    Place $cmbFrom $xL 15 ($R - $xL - 2 * $bw - 16) 26
    Place $btnSaveFrom ($R - 2 * $bw - 8) 13 $bw 30
    Place $btnForget ($R - $bw) 13 $bw 30
    Place $hint1 $xL 46 ($R - $xL) 20

    Place $lbl2 $m 80 160 22
    Place $cmbTmpl $xL 77 ($R - $xL - $bw - 8) 26
    Place $btnRefresh ($R - $bw) 75 $bw 30
    Place $hint2 $xL 108 ($R - $xL) 20
    Place $lblCheck $xL 128 ($R - $xL) 20

    Place $lbl3 $m 164 160 22
    Place $btnLoad $xL 160 160 30
    Place $btnPasteH ($xL + 170) 160 150 30
    Place $btnClear ($xL + 330) 160 90 30
    Place $hint3 $xL 196 ($R - $xL) 20
    Place $lblInfo $xL 216 ($R - $xL) 20

    Place $split $m 242 ($R - $m) ([Math]::Max(200, $H - 242 - $m))
}
function Layout-Bottom {
    $W = $bp.ClientSize.Width / $S; $H = $bp.ClientSize.Height / $S
    Place $lbl4 0 14 90 22
    Place $lblTest 165 14 95 22
    Place $txtTest 262 11 260 26
    Place $lblSec 545 14 170 22
    Place $numDelay 718 11 70 26
    Place $btnTest 165 48 150 34
    Place $btnDrafts 325 48 160 34
    Place $btnSend 495 48 180 34
    Place $btnStop 685 48 100 34
    Place $progress 0 92 $W 18
    Place $lblStatus 0 114 $W 20
    Place $txtLog 0 $BottomFixed $W ([Math]::Max(20, $H - $BottomFixed))
}
Layout-Top
$split.Panel1MinSize = (P 80)
$split.Panel2MinSize = (P ($BottomFixed + 26))
try { $split.SplitterDistance = $split.Height - (P ($BottomFixed + 60)) - $split.SplitterWidth } catch {}
Layout-Bottom
$form.Add_Resize({ Layout-Top })
$bp.Add_Resize({ Layout-Bottom })

# ---- Events ----------------------------------------------------------
$saveFrom = {
    $a = $cmbFrom.Text.Trim()
    if ($a -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Show-Msg 'Type a valid email address first.' 'Warning'; return }
    if ($cmbFrom.Items | Where-Object { $_ -ieq $a }) { $lblStatus.Text = "$a is already in the list."; return }
    Remember-Sender $a
    $lblStatus.Text = "$a saved to your sender list."
}
$btnSaveFrom.Add_Click($saveFrom)
$cmbFrom.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.SuppressKeyPress = $true; & $saveFrom } })

$btnForget.Add_Click({
    $a = $cmbFrom.Text.Trim()
    if (-not $a) { return }
    if (-not (Get-SavedSenders | Where-Object { $_ -ieq $a })) { Show-Msg "$a comes from your Outlook profile (or is not saved), so it cannot be removed here."; return }
    Forget-Sender $a
})

$btnRefresh.Add_Click({ try { Load-Drafts } catch { Show-Msg $_.Exception.Message 'Error' } })
$cmbTmpl.Add_SelectedIndexChanged({ try { Check-Template } catch {} })

$btnLoad.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = 'Excel or CSV|*.xlsx;*.xlsm;*.xls;*.csv'
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try { Bind-Table (Load-List $dlg.FileName) ([IO.Path]::GetFileName($dlg.FileName)) }
    catch { Show-Msg ("Could not read the file: " + $_.Exception.Message) 'Error' }
    finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
})

$btnPasteH.Add_Click({ try { Paste-AtCell } catch { Show-Msg $_.Exception.Message 'Error' } })

$btnClear.Add_Click({
    $ok = [System.Windows.Forms.MessageBox]::Show('Empty the sheet?', $Title, 'YesNo', 'Question')
    if ($ok -eq 'Yes') { Bind-Table (New-Table $DefaultColumns) 'typed / pasted' }
})

$grid.Add_KeyDown({
    param($s, $e)
    if ($e.Control -and $e.KeyCode -eq [System.Windows.Forms.Keys]::V) {
        $e.Handled = $true
        try { Paste-AtCell } catch { Show-Msg $_.Exception.Message 'Error' }
    }
})
$grid.Add_ColumnHeaderMouseDoubleClick({ param($s, $e) Rename-Column $e.ColumnIndex })
$grid.Add_DataBindingComplete({
    $attCol = Find-Col 'Attachment'
    foreach ($c in $grid.Columns) {
        $c.SortMode = 'NotSortable'
        $c.ToolTipText = if ($c.Name -eq $attCol) { $AttachTip } else { 'Double-click to rename this column. Use it in the email as {{' + $c.Name + '}}' }
    }
})
$grid.Add_CellToolTipTextNeeded({
    param($s, $e)
    if ($e.RowIndex -ge 0 -and $e.ColumnIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq (Find-Col 'Attachment')) { $e.ToolTipText = $AttachTip }
})
$grid.Add_CellEndEdit({ Update-Info })
$grid.Add_UserDeletedRow({ Update-Info })

$btnTest.Add_Click({ Run-Merge 'test' })
$btnDrafts.Add_Click({ Run-Merge 'drafts' })
$btnSend.Add_Click({ Run-Merge 'send' })
$btnStop.Add_Click({ $script:stop = $true })

$form.Add_Shown({
    try { Load-Senders } catch { Log ('Could not read Outlook accounts: ' + $_.Exception.Message) }
    Bind-Table (New-Table $DefaultColumns) 'typed / pasted'
    try { Load-Drafts } catch { Log ('Could not read Drafts: ' + $_.Exception.Message) }
})
[void]$form.ShowDialog()
