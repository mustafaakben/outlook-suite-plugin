[CmdletBinding()]
param(
    [ValidateSet("Snooze", "List", "Cancel")]
    [string]$Action = "Snooze",
    [string]$EntryID = "",
    [string]$StoreID = "",
    [string]$MessageID = "",
    [datetime]$Until,
    [int]$Minutes = 0,
    [ValidateSet("", "LaterToday", "Tomorrow", "NextWeek")]
    [string]$When = "",
    [string]$Category = "Snoozed",
    [switch]$Confirm,
    [switch]$Json
)

# Outlook Snooze: bring an email back to the top of your Inbox at a later time.
# Classic Outlook has no snooze, so this forwards the email to yourself with Delay Delivery.
#   Snooze   marks the whole thread read, tags it "Snoozed", and schedules a forward of the
#            email to your own address only. It arrives unread as "Reminder: <subject>",
#            and Reply on it goes to the original sender. Nothing in it says "snooze".
#            The original stays where it is. Sends without -Confirm: you are the only recipient.
#   List     snoozed emails still waiting in the Outbox, with their return time
#   Cancel   delete the waiting copy and remove the tag (gated: previews unless -Confirm)
# Time: -Until "2026-12-10 08:00", -Minutes 30, or -When LaterToday (+3 h) | Tomorrow (8:00) |
# NextWeek (Monday 8:00). The copy waits in the Outbox (Exchange: on the server; other
# accounts: Outlook must be running at that time).
# Usage: .\outlook-snooze.ps1 -EntryID "00000000..." -When Tomorrow
# Usage: .\outlook-snooze.ps1 -EntryID "00000000..." -Until "2026-12-10 14:00"
# Usage: .\outlook-snooze.ps1 -Action List
# Usage: .\outlook-snooze.ps1 -Action Cancel -EntryID "00000000..." -Confirm

. "$PSScriptRoot\_common.ps1"

$SnoozePrefix = "Reminder: "
# Internet header that marks a copy made by this script. Its value is the original's Message-ID,
# so Cancel removes only that email's copy ("1" when the original has none, and on older copies).
$SnoozeMarker = "http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-Outlook-Suite-Snooze"

# Every mail item of the email's thread (just the email when it has no conversation).
function Get-ThreadItems($Email) {
    $conv = $null; try { $conv = $Email.GetConversation() } catch { }
    if (-not $conv) { return @($Email) }
    $storeId = $Email.Parent.StoreID
    $items = @()
    $waiting = Get-OutboxEntryIds $Namespace   # never open these: it would stop them from being sent
    $table = $conv.GetTable()
    [void]$table.Columns.Add($script:Prop.LongTermEntryID)
    while (-not $table.EndOfTable) {
        $row = $table.GetNextRow()
        try {
            $longId = $row.Item($script:Prop.LongTermEntryID)
            if ($longId -is [byte[]] -and $waiting.ContainsKey((ConvertTo-HexId $longId))) { continue }
            $it = $Namespace.GetItemFromID([string]$row.Item("EntryID"), $storeId)
            if ([int]$it.Class -eq 43) { $items += $it }
        } catch { }
    }
    if ($items.Count -eq 0) { return @($Email) }
    return $items
}

function Split-Categories($Item) {
    return @(([string]$Item.Categories).Split(',', [System.StringSplitOptions]::RemoveEmptyEntries) | ForEach-Object { $_.Trim() })
}

# Snoozed copies still waiting to be sent, from the Outbox of every mailbox.
# Read through a Table on purpose: opening an item that waits in the Outbox through the
# object model withdraws it from sending, and it would then sit there for good.
function Get-WaitingCopies {
    $out = @()
    foreach ($s in (Get-SearchStores -Namespace $Namespace)) {
        $outbox = $null; try { $outbox = Invoke-ComMethod $s "GetDefaultFolder" @(4) } catch { }
        if (-not $outbox) { continue }
        # Columns: 0 EntryID, 1 Subject, 2 snooze marker, 3 send time (UTC), 4 To.
        $found = Read-FolderTable -Folder $outbox -Columns @("EntryID", "Subject", "$SnoozeMarker/0x0000001F",
            "http://schemas.microsoft.com/mapi/proptag/0x3FEF0040", "http://schemas.microsoft.com/mapi/proptag/0x0E04001F")
        $rows = $found.Rows
        for ($i = 0; $i -lt $found.Total; $i++) {
            if (-not [string]$rows[$i, 2]) { continue }
            $at = $null; try { $at = ([datetime]$rows[$i, 3]).ToLocalTime() } catch { }
            $out += [ordered]@{ Subject = [string]$rows[$i, 1]; ReturnsAt = $at; To = [string]$rows[$i, 4]; Marker = [string]$rows[$i, 2]; EntryID = [string]$rows[$i, 0]; StoreID = (Get-ComProperty $s "StoreID") }
        }
    }
    return $out
}

try {
    $null = Connect-Outlook

    if ($Action -eq "List") {
        $rows = @(foreach ($w in (Get-WaitingCopies)) {
            [ordered]@{ Subject = $w.Subject; ReturnsAt = Format-MailDateIso $w.ReturnsAt; To = $w.To; EntryID = $w.EntryID }
        })
        if ($Json) { Write-Json ([ordered]@{ count = $rows.Count; snoozed = $rows }); exit 0 }
        Write-Host "=== SNOOZED: $($rows.Count) waiting ===" -ForegroundColor Cyan
        foreach ($r in $rows) { Write-Host "  $($r.ReturnsAt)  $($r.Subject)" }
        if ($rows.Count -eq 0) { Write-Host "Nothing is snoozed." -ForegroundColor Gray }
        exit 0
    }

    $email = Get-OutlookItem -Namespace $Namespace -EntryID $EntryID -StoreID $StoreID -MessageID $MessageID
    $subject = $SnoozePrefix + [string]$email.Subject
    $marker = "1"; try { $mid = [string]$email.PropertyAccessor.GetProperty($script:Prop.MessageID); if ($mid) { $marker = $mid } } catch { }

    if ($Action -eq "Cancel") {
        $waiting = @(Get-WaitingCopies | Where-Object { if ($_.Marker -eq "1") { $_.Subject -eq $subject } else { $marker.StartsWith($_.Marker, [StringComparison]::Ordinal) } })   # a table column stops at 255 characters
        if ($waiting.Count -eq 0) { Stop-WithError "No waiting snooze found for '$($email.Subject)'. See -Action List." }
        $details = [ordered]@{ Waiting = "$($waiting.Count) copy, returns $(Format-MailDate $waiting[0].ReturnsAt)" }
        if ((Confirm-ItemAction -Action "delete" -Title "CANCEL SNOOZE" -Item $email -Confirmed ([bool]$Confirm) -Details $details -What "cancelling the snooze") -ne $true) { exit 0 }
        foreach ($w in $waiting) { $Namespace.GetItemFromID($w.EntryID, $w.StoreID).Delete() }
        foreach ($it in (Get-ThreadItems $email)) {
            $cats = Split-Categories $it
            if ($cats -contains $Category) { $it.Categories = (@($cats | Where-Object { $_ -ne $Category }) -join ", "); $it.Save() }
        }
        Write-ActionResult -Title "SNOOZE CANCELLED" -Item $email -Changes ([ordered]@{ Deleted = "$($waiting.Count) waiting copy"; Untagged = $Category }) -Json:$Json -Action "snooze-cancel"
        exit 0
    }

    # --- Snooze ---
    $now = Get-Date
    $at = if ($Until) { $Until }
        elseif ($Minutes -gt 0) { $now.AddMinutes($Minutes) }
        elseif ($When -eq "LaterToday") { $now.AddHours(3) }
        elseif ($When -eq "Tomorrow") { $now.Date.AddDays(1).AddHours(8) }
        elseif ($When -eq "NextWeek") { $now.Date.AddDays($(if ($now.DayOfWeek -eq 'Monday') { 7 } else { (8 - [int]$now.DayOfWeek) % 7 })).AddHours(8) }
        else { $null }
    if (-not $at) { Stop-WithError "Say when: -Until ""2026-12-10 08:00"", -Minutes 30, or -When LaterToday|Tomorrow|NextWeek." }
    if ($at -le $now) { Stop-WithError "The snooze time must be in the future (got $(Format-MailDate $at))." }

    # Your own address: the account that owns the email's mailbox, else the default account.
    $account = $null
    foreach ($a in $Namespace.Accounts) {
        try { if ($a.DeliveryStore.StoreID -eq $email.Parent.StoreID) { $account = $a; break } } catch { }
    }
    if (-not $account) { $account = $Namespace.Accounts.Item(1) }
    $self = [string]$account.SmtpAddress
    if (-not $self) { Stop-WithError "Could not work out your own email address for this mailbox." }

    # Build the copy first, so nothing is tagged when it cannot be sent.
    $copy = $email.Forward()
    $note = "Reminder: $($at.ToString('ddd MMM d, h:mm tt'))`nFrom $($email.SenderName), received $(([datetime]$email.ReceivedTime).ToString('ddd MMM d, h:mm tt'))."
    if ([int]$copy.BodyFormat -eq 2) { Set-ReplyBlock -Item $copy -Html (ConvertTo-OutlookHtml $note) -RemoveAutoSignature }
    else { $copy.Body = $note + "`r`n`r`n" + $copy.Body }
    $copy.Subject = $subject
    $copy.SendUsingAccount = $account
    $copy.DeferredDeliveryTime = $at
    $copy.PropertyAccessor.SetProperty($SnoozeMarker, $marker)
    # Reply on the copy goes to the original sender, not back to you.
    $sender = Get-SenderSmtp $email
    if ($sender -and $sender -ine $self) { [void]$copy.ReplyRecipients.Add($sender); [void]$copy.ReplyRecipients.ResolveAll() }
    while ($copy.Recipients.Count -gt 0) { $copy.Recipients.Remove(1) }
    $r = $copy.Recipients.Add($self); $r.Type = 1
    Assert-OutlookRecipients $copy
    if ($copy.Recipients.Count -ne 1) { throw "The snoozed copy must go to you only; it has $($copy.Recipients.Count) recipients. Nothing was sent." }

    # Whole thread: read and tagged. Done before sending, because touching an item that
    # already waits in the Outbox would stop it from going out.
    if (-not (Get-OutlookCategory $Namespace $Category)) { try { [void]$Namespace.Categories.Add($Category, 1) } catch { } }
    $thread = @(Get-ThreadItems $email)
    foreach ($it in $thread) {
        $cats = Split-Categories $it
        $changed = $false
        if ($it.UnRead) { $it.UnRead = $false; $changed = $true }
        if ($cats -notcontains $Category) { $it.Categories = (@($cats) + $Category) -join ", "; $changed = $true }
        if ($changed) { $it.Save() }
    }

    $copy.Send()

    $changes = [ordered]@{ ReturnsAt = Format-MailDate $at; SentTo = "$self (only you)"; ReturnSubject = $subject; ReplyGoesTo = $(if ($sender -and $sender -ine $self) { $sender } else { $self }); Thread = "$($thread.Count) message(s) marked read and tagged '$Category'" }
    Write-ActionResult -Title "EMAIL SNOOZED" -Item $email -Changes $changes -Json:$Json -Action "snooze"
}
catch {
    Stop-WithError $_
}
