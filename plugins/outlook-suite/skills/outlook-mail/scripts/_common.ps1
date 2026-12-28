# Shared helpers for the outlook-mail scripts.
# Dot-source at the top of a script:  . "$PSScriptRoot\_common.ps1"
#
# Works in two modes:
#   - standalone (pwsh -File script.ps1 ...): connects to Outlook once per call.
#   - inside outlook-host.ps1: reuses the warm Outlook session in $global:OutlookSuite.

Set-StrictMode -Off

# Assert-OutlookRecipients lives in recipient-resolution.ps1. Only scripts that compose mail
# call it, so that file is read at the first call instead of on every script start.
function Assert-OutlookRecipients {
    param($Mail)
    . "$PSScriptRoot\recipient-resolution.ps1"   # defines the real function in this scope
    Assert-OutlookRecipients $Mail
}

# ---------------------------------------------------------------------------
# Direct COM calls
# ---------------------------------------------------------------------------

# PowerShell reads the whole type description of an Outlook object the first time each type
# is used (10 to 30 ms per type, on every standalone call) and then takes about 1 ms per call.
# These two helpers call a member by its name instead: about 0.5 ms and no type description.
# They are used on the paths nearly every script goes through (connect, folder, list, one
# item). Ordinary $object.Member syntax gives the same values. Inside a loop over many
# objects of one type it is the faster choice (about 0.2 ms per call once the type is known).
$script:ComObjectType = [System.__ComObject]

# Reads a property the way $Object.Name does: a property Outlook refuses to read, one this kind
# of item does not have, or a missing object gives nothing, never an error.
function Get-ComProperty {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return }
    try { $value = $script:ComObjectType.InvokeMember($Name, [Reflection.BindingFlags]::GetProperty, $null, $Object, $null) }
    catch { return }
    if ($null -ne $value) { return , $value }   # the comma keeps arrays and Outlook collections whole
}

# Sets a property the way $Object.Name = $Value does (an error is raised when Outlook refuses).
function Set-ComProperty {
    param($Object, [string]$Name, $Value)
    $plain = $null; if ($null -ne $Value) { $plain = $Value.PSObject.BaseObject }
    try { [void]$script:ComObjectType.InvokeMember($Name, [Reflection.BindingFlags]::SetProperty, $null, $Object, @(, $plain)) }
    catch { throw (Get-InnermostException $_.Exception) }
}

function Invoke-ComMethod {
    param($Object, [string]$Name, [object[]]$Arguments = @())
    # Values that came out of a pipeline carry a PowerShell wrapper that COM cannot read.
    $plain = [object[]]::new($Arguments.Count)
    for ($i = 0; $i -lt $Arguments.Count; $i++) { if ($null -ne $Arguments[$i]) { $plain[$i] = $Arguments[$i].PSObject.BaseObject } }
    try { $value = $script:ComObjectType.InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod, $null, $Object, $plain) }
    catch { throw (Get-InnermostException $_.Exception) }
    if ($null -ne $value) { return , $value }
}

# The members of an Outlook collection (Accounts, Categories, Recipients, Attachments), in order.
function Get-ComItems($Collection) {
    $count = Get-ComProperty $Collection "Count"
    for ($i = 1; $i -le $count; $i++) { Invoke-ComMethod $Collection "Item" @($i) }
}

# The error Outlook raised, without the wrappers .NET puts around a call made by name.
function Get-InnermostException($Exception) {
    while ($Exception.InnerException) { $Exception = $Exception.InnerException }
    return $Exception
}

# ---------------------------------------------------------------------------
# Connection
# ---------------------------------------------------------------------------

# Returns the Outlook Application object and sets $script:Outlook / $script:Namespace
# in the calling script. No fixed sleep: Outlook is only waited on when this call
# had to start it.
function Connect-Outlook {
    if ($global:OutlookSuite -and $global:OutlookSuite.App) {
        try {
            # A method call, not a property read: on a dead session (Outlook closed or
            # crashed) PowerShell returns $null for COM properties instead of throwing.
            $null = $global:OutlookSuite.App.GetNamespace("MAPI").GetDefaultFolder(6)
            $script:Outlook = $global:OutlookSuite.App
            $script:Namespace = $global:OutlookSuite.Namespace
            return $global:OutlookSuite.App
        } catch {
            $global:OutlookSuite.App = $null   # stale session, reconnect below
        }
    }

    $wasRunning = Test-OutlookRunning
    if (-not $wasRunning) { Start-OutlookWindow }
    # Activator instead of New-Object -ComObject: the cmdlet costs about 20 ms more per call.
    $type = [type]::GetTypeFromProgID("Outlook.Application")
    if (-not $type) { throw "Outlook is not installed on this computer (Outlook.Application is not registered)." }
    $app = [Activator]::CreateInstance($type)
    $ns = Invoke-ComMethod $app "GetNamespace" @("MAPI")
    if (-not $wasRunning) { Wait-OutlookProfile $ns }
    if ($global:OutlookSuite) {
        $global:OutlookSuite.App = $app
        $global:OutlookSuite.Namespace = $ns
        $global:OutlookSuite.People = $null   # holds folder objects of the old session
    }
    # Plain assignment: Set-Variable inspects the Outlook objects it is given (20 ms or more).
    $script:Outlook = $app
    $script:Namespace = $ns
    return $app
}

# Starts Outlook and waits for its window. Kept out of Connect-Outlook so the usual call, with
# Outlook already open, does not compile this code.
function Start-OutlookWindow {
    # Start Outlook with its window, never headless through COM: after a crash, a
    # COM-started Outlook waits on a recovery prompt it cannot show and blocks every call.
    Start-Process outlook.exe
    $deadline = (Get-Date).AddSeconds(90)
    while (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })) {
        if ((Get-Date) -gt $deadline) {
            throw "Outlook did not start within 90 s. Open Outlook once by hand (it may be showing a prompt) and retry."
        }
        Start-Sleep -Milliseconds 500
    }
}

# After a fresh start: waits until the profile is loaded (up to 30 s).
function Wait-OutlookProfile($Namespace) {
    $deadline = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $deadline) {
        try { if ($Namespace.DefaultStore) { break } } catch { }
        Start-Sleep -Milliseconds 250
    }
}

function Test-InOutlookHost { return [bool]($global:OutlookSuite -and $global:OutlookSuite.InHost) }

# True when Outlook is running. Finding a process by name scans every process (about 45 ms in
# a fresh PowerShell); looking one up by its id takes about 9 ms. So the id found last time is
# kept in a small file and tried first. The scan runs only when that id has ended or now
# belongs to another program, so the answer is always the same as the scan's.
function Test-OutlookRunning {
    $idFile = "$env:LOCALAPPDATA\outlook-suite\outlook.pid"
    try {
        $id = [int][IO.File]::ReadAllText($idFile)
        if ([Diagnostics.Process]::GetProcessById($id).ProcessName -eq "OUTLOOK") { return $true }
    } catch { }   # no file yet, or that process has ended
    $found = [Diagnostics.Process]::GetProcessesByName("OUTLOOK")
    if ($found.Count -eq 0) { return $false }
    try {
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($idFile))
        [IO.File]::WriteAllText($idFile, [string]$found[0].Id)
    } catch { }   # the file only saves time; a call never fails over it
    return $true
}

# ---------------------------------------------------------------------------
# Errors and output
# ---------------------------------------------------------------------------

# Print "Error: ..." and exit 1. Accepts a string or an ErrorRecord.
function Stop-WithError {
    param($Message, [string]$Hint = "")
    $trace = ""
    if ($Message -is [System.Management.Automation.ErrorRecord]) { $trace = $Message.ScriptStackTrace; $Message = $Message.Exception.Message }
    Write-Host "Error: $Message" -ForegroundColor Red
    if ($env:OUTLOOK_SUITE_DEBUG -eq "1" -and $trace) { Write-Host $trace -ForegroundColor DarkGray }
    if ($Hint) { Write-Host "Hint: $Hint" -ForegroundColor Gray }
    exit 1
}

# Writes an object as compact JSON to stdout (used when a script gets -Json).
# Non-ASCII characters are written as \uXXXX, so the JSON survives any console code page
# (a hidden or OEM console turns a curly quote into a plain " and breaks the document).
function Write-Json {
    param($InputObject, [int]$Depth = 8)
    $json = $InputObject | ConvertTo-Json -Depth $Depth -Compress
    Write-Output ([regex]::Replace($json, '[^\x00-\x7F]', { param($m) '\u{0:x4}' -f [int][char]$m.Value }))
}

# Binary MAPI id (EntryID, ConversationID) as the hex string Outlook uses.
# BitConverter instead of [Convert]::ToHexString, which Windows PowerShell 5.1 lacks.
function ConvertTo-HexId([byte[]]$Bytes) { return [BitConverter]::ToString($Bytes).Replace("-", "") }

# Date shown to agents: local time with UTC offset, e.g. 2026-10-22 09:15 -04:00
function Format-MailDate {
    param($Date)
    if (-not $Date) { return "" }
    $d = [datetime]$Date
    if ($d.Year -ge 4500) { return "" }   # Outlook's "none" date (4501-01-01)
    $dto = [datetimeoffset]::new($d)
    return $dto.ToString("yyyy-MM-dd HH:mm zzz")
}

# Date for JSON: ISO 8601 with offset.
function Format-MailDateIso {
    param($Date)
    if (-not $Date) { return $null }
    $d = [datetime]$Date
    if ($d.Year -ge 4500) { return $null }
    return ([datetimeoffset]::new($d)).ToString("yyyy-MM-ddTHH:mm:sszzz")
}

# Date literal for Items.Restrict / Table.Restrict JET filters. Outlook parses these
# with the same Windows locale as this process, so the short general format is safe here.
function Format-JetDate {
    param([datetime]$Date)
    return $Date.ToString("g")
}

# ---------------------------------------------------------------------------
# Folders
# ---------------------------------------------------------------------------

$script:WellKnownFolders = @{
    "inbox" = 6; "sent" = 5; "sent items" = 5; "drafts" = 16; "deleted" = 3; "deleted items" = 3
    "junk" = 23; "junk email" = 23; "outbox" = 4
}

function Get-FolderCache {
    if ($global:OutlookSuite) {
        if (-not $global:OutlookSuite.FolderCache) { $global:OutlookSuite.FolderCache = @{} }
        return $global:OutlookSuite.FolderCache
    }
    if (-not $script:FolderCacheLocal) { $script:FolderCacheLocal = @{} }
    return $script:FolderCacheLocal
}

# Stores worth searching: the default store first, then other cached mailbox stores.
# Public-folder stores (ExchangeStoreType 2) are slow and skipped unless -AllStores.
function Get-SearchStores {
    param($Namespace, [switch]$AllStores)
    $default = Get-ComProperty $Namespace "DefaultStore"
    $defaultId = Get-ComProperty $default "StoreID"
    $list = New-Object System.Collections.ArrayList
    [void]$list.Add($default)
    foreach ($s in (Get-ComItems (Get-ComProperty $Namespace "Stores"))) {
        if ((Get-ComProperty $s "StoreID") -eq $defaultId) { continue }
        if (-not $AllStores) {
            try { if ((Get-ComProperty $s "ExchangeStoreType") -eq 2) { continue } } catch { }
        }
        [void]$list.Add($s)
    }
    return $list
}

function Find-FolderByName {
    param($Root, [string]$Name, [int]$MaxDepth = 6)
    # Breadth-first, so the shallowest match wins.
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue(@($Root, 0))
    while ($queue.Count -gt 0) {
        $pair = $queue.Dequeue(); $f = $pair[0]; $depth = $pair[1]
        foreach ($child in $f.Folders) {
            if ($child.Name -ieq $Name) { return $child }
            if ($depth + 1 -lt $MaxDepth) { $queue.Enqueue(@($child, $depth + 1)) }
        }
    }
    return $null
}

# Resolve a folder from a name or path.
#   "Inbox", "Sent", "Drafts", "Deleted", "Junk", "Outbox"   -> default folders
#   "Inbox/Projects/2026"                                      -> path under the default mailbox
#   "someone@x.edu/Inbox/Sub" or "\\someone@x.edu\Inbox"       -> path in a named mailbox
#   "Projects"                                                 -> first folder with that name (default mailbox first)
# Throws when nothing matches. Never falls back to Inbox.
function Resolve-OutlookFolder {
    param($Namespace, [string]$Path = "Inbox", [switch]$AllStores)
    if (-not $Path) { $Path = "Inbox" }
    $cache = Get-FolderCache
    $key = "$($Path.ToLowerInvariant())|$([bool]$AllStores)"
    if ($cache.ContainsKey($key)) {
        # Use the cached folder only if it still has the requested name and place (it may have been
        # renamed, moved or deleted since; the warm host keeps this cache across calls).
        $last = ($Path.Trim().TrimEnd('\', '/') -split '[\\/]')[-1]
        try {
            $hit = $Namespace.GetFolderFromID($cache[$key][0], $cache[$key][1])
            if (($hit.Name -ieq $last -or $script:WellKnownFolders.ContainsKey($last.ToLowerInvariant())) -and $hit.FolderPath -eq $cache[$key][2]) { return $hit }
        } catch { }
        $cache.Remove($key)
    }

    $clean = $Path.Trim().TrimStart('\', '/').Replace('\', '/')
    $parts = @($clean.Split('/', [System.StringSplitOptions]::RemoveEmptyEntries))
    $folder = $null

    if ($parts.Count -eq 1 -and $script:WellKnownFolders.ContainsKey($parts[0].ToLowerInvariant())) {
        $folder = Invoke-ComMethod $Namespace "GetDefaultFolder" @($script:WellKnownFolders[$parts[0].ToLowerInvariant()])
    } elseif ($parts.Count -ge 1) {
        $stores = Get-SearchStores -Namespace $Namespace -AllStores:$AllStores
        # Named mailbox first: "<store display name>/..."
        $start = $null; $rest = $parts
        foreach ($s in $stores) {
            if ($s.DisplayName -ieq $parts[0]) { $start = $s.GetRootFolder(); $rest = @($parts | Select-Object -Skip 1); break }
        }
        if ($start -and $rest.Count -eq 0) { $folder = $start }
        elseif ($parts.Count -gt 1 -or $start) {
            $roots = if ($start) { @($start) } else { @($stores | ForEach-Object { $_.GetRootFolder() }) }
            foreach ($root in $roots) {
                $f = $root
                foreach ($p in $rest) {
                    $next = $null
                    foreach ($child in $f.Folders) { if ($child.Name -ieq $p) { $next = $child; break } }
                    if (-not $next) { $f = $null; break }
                    $f = $next
                }
                if ($f) { $folder = $f; break }
            }
        } else {
            foreach ($s in $stores) {
                $folder = Find-FolderByName -Root $s.GetRootFolder() -Name $parts[0]
                if ($folder) { break }
            }
        }
    }

    if (-not $folder) {
        throw "Folder '$Path' not found. Use outlook-folders.ps1 to see folder paths (add -AllStores to include public folders)."
    }
    # Only the warm host lives long enough to reuse this; a standalone call skips the two id reads.
    if (Test-InOutlookHost) { $cache[$key] = @($folder.EntryID, $folder.StoreID, $folder.FolderPath) }
    return $folder
}

# ---------------------------------------------------------------------------
# Items
# ---------------------------------------------------------------------------

# Get one item by EntryID (preferred) or by -Index (position in a folder's last -Days,
# newest first; volatile, last resort). Throws when not found.
function Get-OutlookItem {
    param(
        $Namespace,
        [string]$EntryID = "",
        [string]$StoreID = "",
        [int]$Index = 0,
        [int]$Days = 7,
        [string]$Folder = "Inbox",
        [string]$DateProperty = "ReceivedTime",
        [string]$MessageID = ""
    )
    if (-not $EntryID -and $MessageID) { return Find-OutlookItemByMessageId -Namespace $Namespace -MessageID $MessageID }
    if ($EntryID) {
        if ($StoreID) {
            try { return (Invoke-ComMethod $Namespace "GetItemFromID" @($EntryID, $StoreID)) } catch { }
        }
        try { return (Invoke-ComMethod $Namespace "GetItemFromID" @($EntryID)) } catch { }
        # Not in the default mailbox: try the other mailboxes, so callers never need a StoreID.
        foreach ($s in (Get-SearchStores -Namespace $Namespace)) {
            try { return $Namespace.GetItemFromID($EntryID, $s.StoreID) } catch { }
        }
        throw "No item found with EntryID $($EntryID.Substring(0, [Math]::Min(16, $EntryID.Length)))... It may have been moved (moving can change the EntryID) or deleted. Run outlook-find.ps1 again to get a current EntryID."
    }
    if ($Index -gt 0) {
        if (-not $Json) { Write-Host "Note: -Index is volatile (positions shift as mail arrives). Prefer -EntryID." -ForegroundColor DarkGray }
        $f = Resolve-OutlookFolder -Namespace $Namespace -Path $Folder
        $since = Format-JetDate (Get-Date).AddDays(-$Days)
        $items = $f.Items.Restrict("[$DateProperty] >= '$since'")
        $items.Sort("[$DateProperty]", $true)
        if ($Index -le $items.Count) { return $items.Item($Index) }
        throw "No item at -Index $Index in '$Folder' for the last $Days days ($($items.Count) items). Use -EntryID from outlook-find.ps1."
    }
    throw "Provide -EntryID (preferred), -MessageID or -Index to choose an email."
}

# True when a folder is Deleted Items or inside it. Deleting there is permanent.
function Test-InDeletedItems($Folder) {
    $deleted = $null; try { $deleted = $Folder.Store.GetDefaultFolder(3).FolderPath } catch { }
    return [bool]($deleted -and ($Folder.FolderPath -eq $deleted -or $Folder.FolderPath.StartsWith("$deleted\", [StringComparison]::OrdinalIgnoreCase)))
}

# EntryIDs of everything waiting in the Outbox of every mailbox -> subject. Read through a Table on
# purpose: opening an item that waits in the Outbox stops it from being sent.
function Get-OutboxEntryIds($Namespace) {
    $ids = @{}
    foreach ($s in (Get-SearchStores -Namespace $Namespace)) {
        $outbox = $null; try { $outbox = Invoke-ComMethod $s "GetDefaultFolder" @(4) } catch { }
        if (-not $outbox) { continue }
        try { $found = Read-FolderTable -Folder $outbox -Columns @("Subject", $script:Prop.LongTermEntryID) } catch { continue }   # an unreadable shared mailbox
        for ($i = 0; $i -lt $found.Total; $i++) { if ($found.Rows[$i, 1] -is [byte[]]) { $ids[(ConvertTo-HexId $found.Rows[$i, 1])] = [string]$found.Rows[$i, 0] } }
    }
    return $ids
}

# The email with this Internet Message-ID, wherever it is now: every mail folder of each mailbox,
# the default mailbox first; the first match wins. The Message-ID survives moves between folders,
# while the EntryID (and the WebLink built from it) changes. Not found takes a few seconds.
function Find-OutlookItemByMessageId {
    param($Namespace, [string]$MessageID)
    $id = "<$($MessageID.Trim().Trim('<', '>'))>"
    $filter = "@SQL=""$($script:Prop.MessageID)"" = '$(ConvertTo-DaslText $id)'"
    foreach ($store in (Get-SearchStores -Namespace $Namespace)) {
        $folders = Get-MailSubfolders $store.GetRootFolder()
        foreach ($f in $folders) {
            try {
                $t = $f.GetTable($filter)
                $t.Columns.RemoveAll(); [void]$t.Columns.Add($script:Prop.LongTermEntryID)
                if ($t.GetRowCount() -eq 0) { continue }
                $rows = $t.GetArray(1)
                return $Namespace.GetItemFromID((ConvertTo-HexId $rows[0, 0]), $store.StoreID)
            } catch { }
        }
    }
    throw "No email with Message-ID $id in any mail folder. It may have been deleted permanently."
}

# SMTP address of an address entry or the sender, resolving Exchange (EX) addresses.
$script:PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
$script:PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"

function Get-SenderSmtp {
    param($Item)
    try {
        $addr = Get-ComProperty $Item "SenderEmailAddress"
        if ($addr -and $addr -notmatch '^/O=') { return $addr }
        try { $smtp = Invoke-ComMethod (Get-ComProperty $Item "PropertyAccessor") "GetProperty" @($script:PR_SENDER_SMTP); if ($smtp) { return $smtp } } catch { }
        try { $ex = $Item.Sender.GetExchangeUser(); if ($ex) { return $ex.PrimarySmtpAddress } } catch { }
        return $addr
    } catch { return "" }
}

function Get-RecipientList {
    param($Item, [int]$Type)   # 1 = To, 2 = CC, 3 = BCC
    return (Get-RecipientLists $Item)[$Type]
}

# To, CC and BCC of an item from one pass over its recipients: @{ 1 = To; 2 = CC; 3 = BCC }.
function Get-RecipientLists {
    param($Item)
    $lists = @{ 1 = @(); 2 = @(); 3 = @() }
    try {
        foreach ($r in (Get-ComItems (Get-ComProperty $Item "Recipients"))) {
            $type = [int](Get-ComProperty $r "Type")
            if (-not $lists.ContainsKey($type)) { continue }
            $name = Get-ComProperty $r "Name"; $addr = Get-ComProperty $r "Address"
            if (-not $addr -or $addr -match '^/O=') {
                try { $addr = Invoke-ComMethod (Get-ComProperty $r "PropertyAccessor") "GetProperty" @($script:PR_SMTP_ADDRESS) } catch { }
            }
            $lists[$type] += if ($addr -and $addr -ne $name) { "$name <$addr>" } else { $name }
        }
    } catch { }
    return $lists
}

$script:ImportanceNames = @{ 0 = "Low"; 1 = "Normal"; 2 = "High" }

$script:CategoryColors = @("None", "Red", "Orange", "Peach", "Yellow", "Green", "Teal", "Olive", "Blue", "Purple",
    "Maroon", "Steel", "DarkSteel", "Gray", "DarkGray", "Black", "DarkRed", "DarkOrange", "DarkPeach", "DarkYellow",
    "DarkGreen", "DarkTeal", "DarkOlive", "DarkBlue", "DarkPurple", "DarkMaroon")

# Color given as a name ("Green") or an index ("5") -> index 0..25.
function Resolve-CategoryColor([string]$Color) {
    if ($Color -match '^\d+$' -and [int]$Color -le 25) { return [int]$Color }
    for ($i = 0; $i -lt $script:CategoryColors.Count; $i++) { if ($script:CategoryColors[$i] -ieq $Color) { return $i } }
    throw "Unknown color '$Color'. Use a name ($($script:CategoryColors -join ', ')) or 0-25."
}

function Get-OutlookCategory($Namespace, [string]$Name) {
    foreach ($c in $Namespace.Categories) { if ($c.Name -ieq $Name) { return $c } }
    return $null
}

# A full description of one item, used by single-item views and action results.
function ConvertTo-MailRecord {
    param($Item, [switch]$WithRecipients, [switch]$WithBody, [string]$Links = "domain")
    $rec = [ordered]@{
        EntryID        = [string](Get-ComProperty $Item "EntryID")
        StoreID        = ""
        ConversationID = ""
        MessageID      = ""
        WebLink        = ""
        Folder         = ""
        Subject        = [string](Get-ComProperty $Item "Subject")
        From           = ""
        Date           = $null
        Unread         = $null
        Importance     = ""
        Flag           = ""
        Categories     = [string](Get-ComProperty $Item "Categories")
        Attachments    = @()
    }
    $parent = $null; try { $parent = Get-ComProperty $Item "Parent" } catch { }
    try { $rec.StoreID = Get-ComProperty $parent "StoreID" } catch { }
    try { $rec.ConversationID = Get-ComProperty $Item "ConversationID" } catch { }
    try { $rec.MessageID = [string](Invoke-ComMethod (Get-ComProperty $Item "PropertyAccessor") "GetProperty" @($script:Prop.MessageID)) } catch { }
    try { $rec.WebLink = Get-MailWebLink -Namespace (Get-ComProperty $Item "Session") -EntryID $rec.EntryID -StoreID $rec.StoreID } catch { }
    try { $rec.Folder = Get-ComProperty $parent "FolderPath" } catch { }
    try {
        $name = Get-ComProperty $Item "SenderName"; $smtp = Get-SenderSmtp $Item
        $rec.From = if ($smtp -and $smtp -ne $name) { "$name <$smtp>" } else { $name }
    } catch { }
    $date = $null
    foreach ($p in "ReceivedTime", "SentOn", "LastModificationTime") {
        try { $v = Get-ComProperty $Item $p; if ($v -and ([datetime]$v).Year -lt 4500) { $date = $v; break } } catch { }
    }
    $rec.Date = $date
    try { $rec.Unread = [bool](Get-ComProperty $Item "UnRead") } catch { }
    try { $rec.Importance = $script:ImportanceNames[[int](Get-ComProperty $Item "Importance")] } catch { }
    try {
        $rec.Flag = switch ([int](Get-ComProperty $Item "FlagStatus")) { 2 { "Flagged" } 1 { "Complete" } default { "" } }
        if ($rec.Flag) {
            $due = Get-ComProperty $Item "TaskDueDate"
            if ($due -and ([datetime]$due).Year -lt 4500) { $rec.Flag += " (due $(Format-MailDate $due))" }
        }
    } catch { }
    try {
        foreach ($a in (Get-ComItems (Get-ComProperty $Item "Attachments"))) { $rec.Attachments += Get-ComProperty $a "FileName" }
    } catch { }
    if ($WithRecipients) {
        $recipients = Get-RecipientLists $Item
        $rec.To = @($recipients[1]); $rec.CC = @($recipients[2]); $rec.BCC = @($recipients[3])
    }
    if ($WithBody) {
        $html = ""; try { $html = Get-ComProperty $Item "HTMLBody" } catch { }
        $res = Format-MailLinks -Text (Get-ComProperty $Item "Body") -Html $html -Mode $Links
        $rec.Body = $res.Text
        $rec.Links = $res.Links
    }
    return $rec
}

# Text rendering of a record. Shows every field an agent needs to act on the item.
function Write-MailRecord {
    param($Record, [string]$Header = "", [switch]$LinkTable)
    if ($Header) { Write-Host $Header -ForegroundColor Cyan }
    Write-Host "  EntryID: $($Record.EntryID)"
    # StoreID is long and not needed (lookups search every mailbox); it stays in -Json output.
    if ($Record.ConversationID) { Write-Host "  ConversationID: $($Record.ConversationID)" -ForegroundColor DarkGray }
    if ($Record.MessageID) { Write-Host "  Message-ID: $($Record.MessageID)" -ForegroundColor DarkGray }
    if ($Record.WebLink) { Write-Host "  WebLink: $($Record.WebLink)" -ForegroundColor DarkGray }
    if ($Record.Folder) { Write-Host "  Folder: $($Record.Folder)" -ForegroundColor DarkGray }
    Write-Host "  Subject: $($Record.Subject)" -ForegroundColor Yellow
    if ($Record.From) { Write-Host "  From: $($Record.From)" }
    if ($Record.Contains("To") -and $Record.To) { Write-Host "  To: $($Record.To -join '; ')" }
    if ($Record.Contains("CC") -and $Record.CC) { Write-Host "  CC: $($Record.CC -join '; ')" }
    if ($Record.Contains("BCC") -and $Record.BCC) { Write-Host "  BCC: $($Record.BCC -join '; ')" }
    if ($Record.Date) { Write-Host "  Date: $(Format-MailDate $Record.Date)" }
    if ($null -ne $Record.Unread) { Write-Host "  Status: $(if ($Record.Unread) { 'UNREAD' } else { 'read' })" }
    if ($Record.Importance -and $Record.Importance -ne "Normal") { Write-Host "  Importance: $($Record.Importance)" -ForegroundColor Magenta }
    if ($Record.Flag) { Write-Host "  Flag: $($Record.Flag)" -ForegroundColor Red }
    if ($Record.Categories) { Write-Host "  Categories: $($Record.Categories)" -ForegroundColor Green }
    if ($Record.Attachments -and $Record.Attachments.Count -gt 0) { Write-Host "  Attachments ($($Record.Attachments.Count)): $($Record.Attachments -join ', ')" }
    if ($Record.Contains("Preview") -and $Record.Preview) { Write-Host "  Preview: $($Record.Preview)" -ForegroundColor Gray }
    if ($Record.Contains("Body")) {
        Write-Host "  Body:"
        Write-Host $Record.Body
        if ($LinkTable -and $Record.Links -and $Record.Links.Count -gt 0) {
            Write-Host "  Links (full URLs: outlook-links.ps1 -EntryID <EntryID> [-Ref URL-001]):" -ForegroundColor DarkGray
            foreach ($l in $Record.Links) {
                $t = if ($l.Text) { "  ""$($l.Text)""" } else { "" }
                Write-Host "    $($l.Ref)  $($l.Host)$t" -ForegroundColor DarkGray
            }
        }
    }
}

# Standard result of an action on one item: title, the item (EntryID first), what changed.
# -Changes is an ordered hashtable of label -> value. With -Json prints one object instead.
function Write-ActionResult {
    param([string]$Title, $Item, $Changes = [ordered]@{}, [switch]$Json, [string]$Action = "")
    $rec = ConvertTo-MailRecord $Item
    if ($Json) {
        $o = ConvertTo-JsonRecord $rec
        $o.Action = $Action; $o.Result = $Title
        foreach ($k in $Changes.Keys) { $o[$k] = $Changes[$k] }
        Write-Json $o
        return
    }
    Write-Host "=== $Title ===" -ForegroundColor Green
    Write-Host "  EntryID: $($rec.EntryID)"
    if ($rec.MessageID) { Write-Host "  Message-ID: $($rec.MessageID)" -ForegroundColor DarkGray }
    if ($rec.WebLink) { Write-Host "  WebLink: $($rec.WebLink)" -ForegroundColor DarkGray }
    Write-Host "  Subject: $($rec.Subject)" -ForegroundColor Yellow
    if ($rec.From) { Write-Host "  From: $($rec.From)" }
    if ($rec.Date) { Write-Host "  Date: $(Format-MailDate $rec.Date)" }
    if ($rec.Folder) { Write-Host "  Folder: $($rec.Folder)" -ForegroundColor DarkGray }
    foreach ($k in $Changes.Keys) { Write-Host "  ${k}: $($Changes[$k])" -ForegroundColor Cyan }
}

# Shows what an irreversible action would do, then asks Approve-Action. Returns $true to proceed.
function Confirm-ItemAction {
    param([string]$Action, [string]$Title, $Item, [bool]$Confirmed, $Details = [ordered]@{}, [string]$What = "")
    if ($Confirmed -or -not (Test-ConfirmRequired -Action $Action)) { return $true }
    $rec = ConvertTo-MailRecord $Item
    Write-Host "=== $Title (PREVIEW) ===" -ForegroundColor Yellow
    Write-Host "  EntryID: $($rec.EntryID)"
    Write-Host "  Subject: $($rec.Subject)" -ForegroundColor Yellow
    if ($rec.From) { Write-Host "  From: $($rec.From)" }
    if ($rec.Date) { Write-Host "  Date: $(Format-MailDate $rec.Date)" }
    if ($rec.Folder) { Write-Host "  Folder: $($rec.Folder)" -ForegroundColor DarkGray }
    foreach ($k in $Details.Keys) { Write-Host "  ${k}: $($Details[$k])" -ForegroundColor Cyan }
    return (Approve-Action -Action $Action -Confirmed $false -What $(if ($What) { $What } else { $Title.ToLower() }))
}

# JSON-friendly copy of a record (dates as ISO 8601).
function ConvertTo-JsonRecord {
    param($Record)
    $o = [ordered]@{}
    foreach ($k in $Record.Keys) {
        # Plain assignment: an if-expression would unroll empty arrays to {} under Windows PowerShell 5.1
        $o[$k] = $Record[$k]
        if ($k -eq "Date") { $o[$k] = Format-MailDateIso $Record[$k] }
    }
    return $o
}

# ---------------------------------------------------------------------------
# Web links: the same email in Outlook on the web
# ---------------------------------------------------------------------------

# Outlook on the web and Graph's webLink name an item by one id: type 3 (mailbox item), the
# mailbox GUID as text, then the item's EntryID, run-length compressed and base64 encoded.
# Exchange accounts carry their mailbox GUID in the MAPI/HTTP address Outlook connects to
# (Account.ExchangeMailboxServerName ends "?MailboxId=<guid>@<domain>"). Mail in any other
# store (IMAP, POP, a PST, a shared mailbox that is not an account) gets no link.

function Get-WebLinkCache {
    if ($global:OutlookSuite) {
        if (-not $global:OutlookSuite.WebLinkCache) { $global:OutlookSuite.WebLinkCache = @{} }
        return $global:OutlookSuite.WebLinkCache
    }
    if (-not $script:WebLinkCacheLocal) { $script:WebLinkCacheLocal = @{} }
    return $script:WebLinkCacheLocal
}

# Mailbox GUID and web host of a store, or $null. The accounts are read once per store.
function Get-MailboxWebInfo {
    param($Namespace, [string]$StoreID)
    if (-not $StoreID) { return $null }
    $cache = Get-WebLinkCache
    if ($cache.ContainsKey($StoreID)) { return $cache[$StoreID] }
    $info = $null
    foreach ($a in (Get-ComItems (Get-ComProperty $Namespace "Accounts"))) {
        try {
            if ((Get-ComProperty (Get-ComProperty $a "DeliveryStore") "StoreID") -ne $StoreID) { continue }
            if ([string](Get-ComProperty $a "ExchangeMailboxServerName") -match 'MailboxId=([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})@') {
                $guid = $Matches[1].ToLowerInvariant()
                # Outlook.com mailboxes (GUID ending in 16 zeros) open on outlook.live.com.
                $webHost = if ($guid.EndsWith("-0000-000000000000")) { "outlook.live.com" } else { "outlook.office365.com" }
                $info = @{ Guid = $guid; Host = $webHost }
            }
        } catch { }
        if ($info) { break }
    }
    $cache[$StoreID] = $info
    return $info
}

# Outlook on the web item id for an EntryID in the mailbox with this GUID, in standard base64
# (Graph's "id" field is the same value with - and _ in place of + and /).
function ConvertTo-OwaItemId {
    param([string]$EntryID, [string]$MailboxGuid)
    # The bytes are handled as Latin-1 text (one character per byte), so .NET does the work in
    # two calls; a PowerShell loop over every byte took about 2 ms per email.
    if (-not $script:OwaRun) {
        # Built at the first web link, so scripts that make none do not pay for it.
        $script:Latin1 = [Text.Encoding]::GetEncoding(28591)
        # A run of one byte, 2 to 257 long.
        $script:OwaRun = [regex]::new('(.)\1{1,256}', [Text.RegularExpressions.RegexOptions]::Singleline)
        $script:OwaRunPack = [Text.RegularExpressions.MatchEvaluator] { param($m) $m.Value.Substring(0, 2) + [char]($m.Length - 2) }
    }
    $eid = ConvertFrom-HexId $EntryID
    $raw = "$([char]3)" +                                                # mailbox item, GUID based
        [char]$MailboxGuid.Length + [char]0 + $MailboxGuid +             # 16-bit length, GUID text
        [char]0 +                                                        # no special processing
        [char]($eid.Length -band 0xFF) + [char]($eid.Length -shr 8) + $script:Latin1.GetString($eid)
    # Run-length step: a byte that repeats is written twice, then the number of further repeats.
    $packed = "$([char]1)" + $script:OwaRun.Replace($raw, $script:OwaRunPack)   # 1 = compressed
    if ($packed.Length -le $raw.Length) { return [Convert]::ToBase64String($script:Latin1.GetBytes($packed)) }
    return [Convert]::ToBase64String($script:Latin1.GetBytes("$([char]0)" + $raw))   # 0 = stored as is
}

# Hex text -> bytes. [Convert]::FromHexString needs .NET 5; Windows PowerShell 5.1 has SoapHexBinary.
function ConvertFrom-HexId([string]$Hex) {
    if ($PSVersionTable.PSVersion.Major -ge 7) { return , [Convert]::FromHexString($Hex) }
    return , [System.Runtime.Remoting.Metadata.W3cXsd2001.SoapHexBinary]::Parse($Hex).Value
}

# Link that opens the email in Outlook on the web (the same URL as Graph's webLink),
# or "" when its mailbox has no web address.
function Get-MailWebLink {
    param($Namespace, [string]$EntryID, [string]$StoreID)
    if ($EntryID -notmatch '^(?:[0-9A-Fa-f]{2})+$') { return "" }
    $info = Get-MailboxWebInfo -Namespace $Namespace -StoreID $StoreID
    if (-not $info) { return "" }
    $id = ConvertTo-OwaItemId -EntryID $EntryID -MailboxGuid $info.Guid
    return "https://$($info.Host)/owa/?ItemID=$([uri]::EscapeDataString($id))&exvsurl=1&viewmodel=ReadMessageItem"
}

# Fills MessageID and WebLink on list records (call it for the rows shown only). Records need
# EntryID and StoreID. A table column stops at 255 characters, so a Message-ID that long is
# re-read from the item.
function Add-MailListLinks {
    param($Namespace, $Records)
    foreach ($r in $Records) {
        if (([string]$r.MessageID).Length -ge 255) {
            try { $r.MessageID = [string]$Namespace.GetItemFromID($r.EntryID, $r.StoreID).PropertyAccessor.GetProperty($script:Prop.MessageID) } catch { }
        }
        try { $r.WebLink = Get-MailWebLink -Namespace $Namespace -EntryID $r.EntryID -StoreID $r.StoreID } catch { }
    }
}

# ---------------------------------------------------------------------------
# Fast listing with Folder.GetTable
# ---------------------------------------------------------------------------

$script:Prop = @{
    LongTermEntryID = "http://schemas.microsoft.com/mapi/proptag/0x66700102"   # same value as item.EntryID
    ConversationID  = "http://schemas.microsoft.com/mapi/proptag/0x30130102"
    MessageFlags    = "http://schemas.microsoft.com/mapi/proptag/0x0E070003"   # bit 1 = read
    HasAttach       = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"
    FlagStatus      = "http://schemas.microsoft.com/mapi/proptag/0x10900003"
    SenderSmtp      = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
    Preview         = "urn:schemas:httpmail:textdescription"                   # first 255 chars of the body
    MessageID       = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"   # Internet Message-ID header
}

function ConvertTo-DaslText([string]$s) { return $s.Replace("'", "''") }

# The display name Outlook has for an address ("" for plain names and unknown addresses).
function Get-RecipientDisplayName([string]$Address) {
    if ($Address -notmatch '@') { return "" }
    if (-not $script:RecipientNames) { $script:RecipientNames = @{} }
    if (-not $script:RecipientNames.ContainsKey($Address)) {
        $name = ""
        try { $r = $Namespace.CreateRecipient($Address); if ($r.Resolve()) { $name = [string]$r.AddressEntry.Name } } catch { }
        $script:RecipientNames[$Address] = $name
    }
    return $script:RecipientNames[$Address]
}

# Build a DASL filter (all comparisons by namespace; dates in UTC as DASL requires).
function New-MailDaslFilter {
    param(
        [datetime]$From, [datetime]$To,
        [string]$Subject, [string]$Sender, [string]$Recipient,
        [switch]$UnreadOnly, [switch]$ReadOnly, [switch]$HasAttachment, [switch]$Flagged,
        [string]$Importance, [string]$Category, [string]$BodyIndexed
    )
    $q = @()
    $d = '"urn:schemas:httpmail:datereceived"'
    if ($From) { $q += "$d >= '$($From.ToUniversalTime().ToString('g'))'" }
    if ($To) { $q += "$d < '$($To.AddMinutes(1).ToUniversalTime().ToString('g'))'" }   # through the end of that minute
    if ($Subject) { $q += """urn:schemas:httpmail:subject"" LIKE '%$(ConvertTo-DaslText $Subject)%'" }
    if ($Sender) {
        $s = ConvertTo-DaslText $Sender
        $q += "(""urn:schemas:httpmail:fromname"" LIKE '%$s%' OR ""$($script:Prop.SenderSmtp)"" LIKE '%$s%' OR ""urn:schemas:httpmail:fromemail"" LIKE '%$s%')"
    }
    if ($Recipient) {
        # The To line holds display names, so an address is also searched by the name Outlook has for it.
        $who = @($Recipient; Get-RecipientDisplayName $Recipient) | Where-Object { $_ } | Select-Object -Unique
        $q += "(" + (@($who | ForEach-Object { """urn:schemas:httpmail:displayto"" LIKE '%$(ConvertTo-DaslText $_)%'" }) -join " OR ") + ")"
    }
    if ($UnreadOnly) { $q += """urn:schemas:httpmail:read"" = 0" }
    if ($ReadOnly) { $q += """urn:schemas:httpmail:read"" = 1" }
    if ($HasAttachment) { $q += """urn:schemas:httpmail:hasattachment"" = 1" }
    if ($Flagged) { $q += """$($script:Prop.FlagStatus)"" = 2" }
    if ($Importance) {
        $map = @{ "Low" = 0; "Normal" = 1; "High" = 2 }
        $q += """urn:schemas:httpmail:importance"" = $($map[$Importance])"
    }
    $tags = @($Category -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })   # "@A,@B" = any of them
    if ($tags.Count) { $q += "(" + (@($tags | ForEach-Object { """urn:schemas-microsoft-com:office:office#Keywords"" LIKE '%$(ConvertTo-DaslText $_)%'" }) -join " OR ") + ")" }
    if ($BodyIndexed) { $q += """urn:schemas:httpmail:textdescription"" ci_phrasematch '$(ConvertTo-DaslText $BodyIndexed)'" }
    if ($q.Count -eq 0) { return "" }
    return "@SQL=" + ($q -join " AND ")
}

# One table read: the rows of $Folder that pass $Filter, with exactly $Columns, as a 2-D array
# (row, column). -SortBy sorts newest first. -Limit 0 reads every row.
# Returns Total (how many rows match) and Rows ($null when none match). No item is opened.
function Read-FolderTable {
    param($Folder, [string]$Filter = "", [string[]]$Columns, [string]$SortBy = "", [int]$Limit = 0)
    $table = if ($Filter) { Invoke-ComMethod $Folder "GetTable" @($Filter) } else { Invoke-ComMethod $Folder "GetTable" }
    # Counted before the columns and the sort are set up: for no rows that work is wasted.
    $total = Invoke-ComMethod $table "GetRowCount"
    if ($total -eq 0) { return [pscustomobject]@{ Total = 0; Rows = $null } }
    $tableColumns = Get-ComProperty $table "Columns"
    Invoke-ComMethod $tableColumns "RemoveAll"
    foreach ($c in $Columns) { $null = Invoke-ComMethod $tableColumns "Add" @($c) }
    if ($SortBy) { Invoke-ComMethod $table "Sort" @($SortBy, $true) }
    $n = if ($Limit -gt 0) { [Math]::Min($Limit, $total) } else { $total }
    $rows = Invoke-ComMethod $table "GetArray" @($n)
    return [pscustomobject]@{ Total = $total; Rows = $rows }
}

# Rows of a folder as list records, newest first. Reads only table columns; no item is opened.
# -CopilotPriority adds that field to each record (one more column of the same table read).
function Get-MailTableRecords {
    param($Folder, [string]$Filter = "", [int]$Limit = 50, [string]$SortBy = "ReceivedTime", [switch]$CopilotPriority)
    $cols = @("EntryID", "Subject", "SenderName", $script:Prop.SenderSmtp, "To", "ReceivedTime",
        $script:Prop.MessageFlags, $script:Prop.HasAttach, "Importance", "Categories", $script:Prop.FlagStatus,
        $script:Prop.Preview, $script:Prop.LongTermEntryID, $script:Prop.ConversationID, $script:Prop.MessageID)
    if ($CopilotPriority) { $cols += $script:CopilotProp.Score }
    $found = Read-FolderTable -Folder $Folder -Filter $Filter -Columns $cols -SortBy $SortBy -Limit ([Math]::Max($Limit, 1))
    $rows = $found.Rows; $total = $found.Total
    $n = [Math]::Min($Limit, $total)
    $list = New-Object System.Collections.Generic.List[object]
    if ($n -le 0) { return [pscustomobject]@{ Total = $total; Records = $list } }
    $store = Get-ComProperty $Folder "StoreID"; $path = Get-ComProperty $Folder "FolderPath"
    for ($i = 0; $i -lt $n; $i++) {
        $eid = $rows[$i, 12]; $eid = if ($eid -is [byte[]]) { ConvertTo-HexId $eid } else { [string]$rows[$i, 0] }
        $conv = $rows[$i, 13]; $conv = if ($conv -is [byte[]]) { ConvertTo-HexId $conv } else { "" }
        $name = [string]$rows[$i, 2]; $smtp = [string]$rows[$i, 3]
        $flags = $rows[$i, 6]
        $flagStatus = [int]$rows[$i, 10]
        $rec = [ordered]@{
            EntryID        = $eid
            StoreID        = $store
            ConversationID = $conv
            MessageID      = [string]$rows[$i, 14]
            WebLink        = ""                      # filled for the rows shown (Add-MailListLinks)
            Folder         = $path
            Subject        = [string]$rows[$i, 1]
            From           = $(if ($smtp -and $smtp -ne $name) { "$name <$smtp>" } else { $name })
            ToLine         = [string]$rows[$i, 4]
            Date           = $rows[$i, 5]
            Unread         = $(if ($null -ne $flags) { -not ([int]$flags -band 1) } else { $null })
            Importance     = $script:ImportanceNames[[int]$rows[$i, 8]]
            Flag           = $(if ($flagStatus -eq 2) { "Flagged" } elseif ($flagStatus -eq 1) { "Complete" } else { "" })
            Categories     = [string]$rows[$i, 9]
            HasAttachments = [bool]$rows[$i, 7]
            Preview        = (Format-Preview ([string]$rows[$i, 11]) 200)
        }
        if ($CopilotPriority) { $rec.CopilotPriority = [string](ConvertTo-CopilotPriority $rows[$i, 15]) }
        $list.Add($rec)
    }
    return [pscustomobject]@{ Total = $total; Records = $list }
}

# The shared search engine behind outlook-find / outlook-read / outlook-search.
# Everything except substring body search runs as one indexed Table query.
# -BodyContains keeps exact substring semantics (nothing missed): it scans only the
# items that already passed the other filters. -FastBody uses the content index
# instead (word match, much faster, may miss mail not yet indexed).
function Find-MailRecords {
    param(
        $Folder,
        [datetime]$From, [datetime]$To,
        [string]$Subject, [string]$Sender, [string]$Recipient, [string]$BodyContains,
        [switch]$FastBody,
        [switch]$UnreadOnly, [switch]$ReadOnly, [switch]$HasAttachment, [switch]$Flagged,
        [string]$Importance, [string]$Category,
        [int]$Limit = 50, [int]$MaxScan = 5000,
        [switch]$CopilotPriority   # add Copilot's priority to each record
    )
    $common = @{ From = $From; To = $To; Subject = $Subject; Sender = $Sender; Recipient = $Recipient
        UnreadOnly = $UnreadOnly; ReadOnly = $ReadOnly; HasAttachment = $HasAttachment; Flagged = $Flagged
        Importance = $Importance; Category = $Category }
    if (-not $From) { $common.Remove("From") }
    if (-not $To) { $common.Remove("To") }

    if (-not $BodyContains -or $FastBody) {
        if ($BodyContains) { $common.BodyIndexed = $BodyContains }
        $filter = New-MailDaslFilter @common
        return Get-MailTableRecords -Folder $Folder -Filter $filter -Limit $Limit -CopilotPriority:$CopilotPriority
    }

    # Exact substring body search over the pre-filtered candidates.
    $filter = New-MailDaslFilter @common
    $items = $Folder.Items
    if ($filter) { $items = $Folder.Items.Restrict($filter) }
    $items.Sort("[ReceivedTime]", $true)
    $hits = New-Object System.Collections.Generic.List[string]
    $scanned = 0; $stopped = ""   # why the scan ended early, so a partial total is never shown as the whole
    foreach ($it in $items) {
        if ($scanned -ge $MaxScan) { $stopped = "only the newest $MaxScan emails were searched; narrow the dates or use -FastBody"; break }
        $scanned++
        try { if (([string]$it.Body).IndexOf($BodyContains, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hits.Add($it.EntryID) } } catch { }
        if ($hits.Count -ge $Limit) { $stopped = "the search stopped at -Limit $Limit; there may be more"; break }
    }
    if ($hits.Count -eq 0) { return [pscustomobject]@{ Total = 0; Records = @(); Scanned = $scanned; Truncated = $stopped } }
    # Re-read the hits through the table so records have the same shape as other searches.
    $all = Get-MailTableRecords -Folder $Folder -Filter $filter -Limit 100000 -CopilotPriority:$CopilotPriority
    $keep = @{}; foreach ($h in $hits) { $keep[$h] = $true }
    $records = @($all.Records | Where-Object { $keep.ContainsKey($_.EntryID) })
    return [pscustomobject]@{ Total = $records.Count; Records = $records; Scanned = $scanned; Truncated = $stopped }
}

# All mail folders under a root (breadth-first), skipping calendar/contacts/tasks/notes folders.
function Get-MailSubfolders {
    param($Root, [int]$MaxDepth = 20)
    $out = New-Object System.Collections.Generic.List[object]
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue(@($Root, 0))
    while ($queue.Count -gt 0) {
        $pair = $queue.Dequeue(); $f = $pair[0]; $d = $pair[1]
        foreach ($c in $f.Folders) {
            $type = 0; try { $type = [int]$c.DefaultItemType } catch { }
            if ($type -eq 0) { $out.Add($c) }   # olMailItem folders only
            if ($d + 1 -lt $MaxDepth) { $queue.Enqueue(@($c, $d + 1)) }
        }
    }
    return , $out
}

# Adds recipients and attachment names by opening each item (slower; for -Detailed).
function Add-MailRecordDetails {
    param($Namespace, $Records)
    foreach ($r in $Records) {
        try {
            $it = $Namespace.GetItemFromID($r.EntryID, $r.StoreID)
            $r.To = @(Get-RecipientList $it 1)
            $r.CC = @(Get-RecipientList $it 2)
            $names = @(); for ($i = 1; $i -le $it.Attachments.Count; $i++) { $names += $it.Attachments.Item($i).FileName }
            $r.Attachments = $names
        } catch { }
    }
}

# Text rendering of list results. Folder and StoreID are printed once, not per row.
function Write-MailList {
    param($Result, $Folder, [string]$Title = "OUTLOOK FIND", [string[]]$Criteria = @(), [int]$Limit = 50)
    Write-Host "=== $Title ===" -ForegroundColor Cyan
    Write-Host "Folder: $(Get-ComProperty $Folder 'FolderPath')"
    if ($Criteria.Count -gt 0) { Write-Host "Filters: $($Criteria -join ' | ')" -ForegroundColor Gray }
    Write-Host ""
    Add-MailListLinks -Namespace (Get-ComProperty $Folder "Session") -Records $Result.Records
    $n = 0
    foreach ($r in $Result.Records) {
        $n++
        Write-Host "--- #$n ---" -ForegroundColor Cyan
        Write-Host "  EntryID: $($r.EntryID)"
        if ($r.ConversationID) { Write-Host "  ConversationID: $($r.ConversationID)" -ForegroundColor DarkGray }
        if ($r.MessageID) { Write-Host "  Message-ID: $($r.MessageID)" -ForegroundColor DarkGray }
        if ($r.WebLink) { Write-Host "  WebLink: $($r.WebLink)" -ForegroundColor DarkGray }
        Write-Host "  Subject: $($r.Subject)" -ForegroundColor Yellow
        Write-Host "  From: $($r.From)"
        if ($r.Contains("To") -and $r.To) { Write-Host "  To: $($r.To -join '; ')" } elseif ($r.ToLine) { Write-Host "  To: $($r.ToLine)" }
        if ($r.Contains("CC") -and $r.CC) { Write-Host "  CC: $($r.CC -join '; ')" }
        Write-Host "  Date: $(Format-MailDate $r.Date)"
        Write-Host "  Status: $(if ($r.Unread) { 'UNREAD' } else { 'read' })"
        if ($r.Importance -and $r.Importance -ne "Normal") { Write-Host "  Importance: $($r.Importance)" -ForegroundColor Magenta }
        if ($r.Flag) { Write-Host "  Flag: $($r.Flag)" -ForegroundColor Red }
        if ($r.Categories) { Write-Host "  Categories: $($r.Categories)" -ForegroundColor Green }
        if ($r.Contains("CopilotPriority") -and $r.CopilotPriority) { Write-Host "  Copilot priority: $($r.CopilotPriority)" -ForegroundColor Magenta }
        if ($r.Contains("Attachments") -and $r.Attachments) { Write-Host "  Attachments ($($r.Attachments.Count)): $($r.Attachments -join ', ')" }
        elseif ($r.HasAttachments) { Write-Host "  Attachments: yes (names: outlook-attachment-save.ps1 -EntryID <id> -ListOnly)" }
        if ($r.Preview) { Write-Host "  Preview: $($r.Preview)" -ForegroundColor Gray }
        Write-Host ""
    }
    if ($n -eq 0) {
        if ($Result.Total -gt 0) { Write-Host "$($Result.Total) matching emails, none shown (-Limit $Limit)." -ForegroundColor Gray }
        else { Write-Host "No matching emails found. Try a larger -Days, fewer filters, or another -Folder (outlook-folders.ps1)." -ForegroundColor Gray }
    } else {
        $more = if ($Result.Total -gt $n) { " of $($Result.Total) matching; raise -Limit for more" } else { "" }
        Write-Host "=== Showing $n$more ===" -ForegroundColor Cyan
        Write-Host "Next: outlook-read-body.ps1 -EntryID <EntryID> | outlook-conversation.ps1 -EntryID <EntryID> | outlook-reply.ps1 -EntryID <EntryID> ..." -ForegroundColor DarkGray
    }
    if ($Result.Truncated) { Write-Host "Not complete: $($Result.Truncated)." -ForegroundColor Yellow }
}

# JSON rendering of list results.
function Write-MailListJson {
    param($Result, $Folder, [hashtable]$Query = @{})
    Add-MailListLinks -Namespace (Get-ComProperty $Folder "Session") -Records $Result.Records
    $records = @(foreach ($r in $Result.Records) {
        $o = ConvertTo-JsonRecord $r
        $o.Remove("Folder"); $o.Remove("StoreID")
        $o
    })
    $o = [ordered]@{ folder = (Get-ComProperty $Folder "FolderPath"); storeId = (Get-ComProperty $Folder "StoreID"); total = $Result.Total; count = $records.Count; query = $Query }
    if ($Result.Truncated) { $o.notComplete = $Result.Truncated }
    $o.items = $records
    Write-Json $o
}

# Resolve -Days / -DateFrom / -DateTo into a [From, To] pair (To may be $null = now).
function Resolve-DateRange {
    param([int]$Days = 7, $DateFrom, $DateTo)
    if ($DateFrom -and $DateTo) { return @([datetime]$DateFrom, ([datetime]$DateTo).Date.AddDays(1).AddMinutes(-1)) }
    if ($DateFrom) { return @([datetime]$DateFrom, $null) }
    if ($DateTo) { $t = ([datetime]$DateTo).Date.AddDays(1).AddMinutes(-1); return @($t.AddDays(-$Days), $t) }
    return @((Get-Date).AddDays(-$Days), $null)
}

# ---------------------------------------------------------------------------
# Copilot insights stored on each message by Exchange (undocumented; names in one place)
# ---------------------------------------------------------------------------

# Score and Headline work as Folder.GetTable columns. Reason and SmartReply must be read
# per item (PropertyAccessor); the "/" in the smart-reply name is written as %2F.
$script:CopilotProp = @{
    Score      = "http://schemas.microsoft.com/mapi/string/{00062008-0000-0000-C000-000000000046}/CopilotInboxScore"
    Headline   = "http://schemas.microsoft.com/mapi/string/{00062008-0000-0000-C000-000000000046}/CopilotInboxHeadline"
    Reason     = "http://schemas.microsoft.com/mapi/string/{00062008-0000-0000-C000-000000000046}/CopilotInboxScoreReason"
    SmartReply = "http://schemas.microsoft.com/mapi/string/{00062008-0000-0000-C000-000000000046}/EntityExtraction%2FSmartReplyForEmail"
}
# Copilot's inbox arrow: 5 high (up), 3 normal (none), 1 low (down). Anything else is "".
$script:CopilotPriorityNames = @{ 5 = "High"; 3 = "Normal"; 1 = "Low" }

function ConvertTo-CopilotPriority($Score) {
    if ($null -eq $Score -or "$Score" -eq "") { return "" }
    $n = [int]$Score
    if ($script:CopilotPriorityNames.ContainsKey($n)) { return $script:CopilotPriorityNames[$n] }
    return ""
}

# Everything Copilot stored on one item. Missing properties give empty values, never errors.
#   Priority (High/Normal/Low/""), Score, Headline, Reason, OriginalScore, SmartReplies (rank order)
function Get-CopilotInsight {
    param($Item)
    $pa = Get-ComProperty $Item "PropertyAccessor"
    # The four properties in one call. A property the item does not have comes back as a
    # negative error code (a real score is 1, 3 or 5), which reads as $null here.
    $names = @($script:CopilotProp.Score, $script:CopilotProp.Headline, $script:CopilotProp.Reason, $script:CopilotProp.SmartReply)
    $values = @{}
    try {
        $read = Invoke-ComMethod $pa "GetProperties" @(, $names)
        for ($i = 0; $i -lt $names.Count; $i++) { if (-not ($read[$i] -is [int] -and $read[$i] -lt 0)) { $values[$names[$i]] = $read[$i] } }
    } catch {
        foreach ($n in $names) { try { $values[$n] = Invoke-ComMethod $pa "GetProperty" @($n) } catch { } }
    }
    $get = { param($name) return $values[$name] }
    $score = & $get $script:CopilotProp.Score
    $info = [ordered]@{
        Priority      = (ConvertTo-CopilotPriority $score)
        Score         = $(if ($null -ne $score) { [int]$score } else { $null })
        Headline      = [string](& $get $script:CopilotProp.Headline)
        Reason        = ""
        OriginalScore = $null
        SmartReplies  = @()
    }
    $reasonJson = & $get $script:CopilotProp.Reason
    if ($reasonJson) {
        try {
            $r = $reasonJson | ConvertFrom-Json
            $info.Reason = [string]$r.Reason
            if ($null -ne $r.OriginalScore) { $info.OriginalScore = [int]$r.OriginalScore }
        } catch { $info.Reason = "" }
    }
    $info.SmartReplies = @(ConvertFrom-SmartReplyJson (& $get $script:CopilotProp.SmartReply))
    return $info
}

# Copilot's suggested replies for one item, in rank order; nothing when it stored none.
# One property read, for lists that need only the replies (Get-CopilotInsight reads four).
function Get-CopilotSmartReplies {
    param($Item)
    $json = $null
    try { $json = Invoke-ComMethod (Get-ComProperty $Item "PropertyAccessor") "GetProperty" @($script:CopilotProp.SmartReply) } catch { }
    return @(ConvertFrom-SmartReplyJson $json)
}

function ConvertFrom-SmartReplyJson($Json) {
    if (-not $Json) { return @() }
    try {
        $entities = @(($Json | ConvertFrom-Json) | ForEach-Object { $_.entities } | Where-Object { $_.value })
        return @($entities | Sort-Object { [double]$_.confidence } | ForEach-Object { [string]$_.value })
    } catch { return @() }
}

# ---------------------------------------------------------------------------
# Links: citation-style references instead of long URLs
# ---------------------------------------------------------------------------

# Unwrap Microsoft Safe Links (and similar ?url= redirectors) to the real target.
function Resolve-RealUrl {
    param([string]$Url)
    if ($Url -match '^https?://[^/]*safelinks\.protection\.outlook\.com/.*?[?&]url=([^&]+)') {
        try { return [uri]::UnescapeDataString($Matches[1]) } catch { }
    }
    return $Url
}

function Get-UrlHost {
    param([string]$Url)
    try {
        $u = if ($Url -match '^(?i)www\.') { "http://$Url" } else { $Url }
        return ([uri]$u).Host -replace '^www\.', ''
    } catch { return ($Url -replace '^(?i)https?://', '').Split('/')[0] }
}

# Replace URLs in a plain-text body with [URL-001] style references.
#   Mode "domain" (default): references inline, plus a list of {Ref, Host, Text, Url}.
#   Mode "full": text unchanged (Safe Links still decoded), list still returned.
#   Mode "none": URLs removed, no list.
# Numbering follows first appearance in the text, so the same message always gives the
# same numbers; outlook-links.ps1 relies on that to return full URLs later.
function Format-MailLinks {
    param([string]$Text, [string]$Html = "", [ValidateSet("domain", "full", "none")][string]$Mode = "domain")
    $result = [ordered]@{ Text = $Text; Links = @() }
    if (-not $Text) { return $result }

    # Anchor text from the HTML body, keyed by real URL.
    $anchorText = @{}
    if ($Html) {
        foreach ($m in [regex]::Matches($Html, '(?is)<a\s[^>]*?href\s*=\s*["'']([^"'']+)["''][^>]*>(.*?)</a>')) {
            $href = Resolve-RealUrl ([System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value))
            $txt = [System.Net.WebUtility]::HtmlDecode(($m.Groups[2].Value -replace '<[^>]+>', '')) -replace '\s+', ' '
            $txt = $txt.Trim()
            if ($txt -and -not $anchorText.ContainsKey($href) -and $txt -ne $href -and $txt.Length -le 80) { $anchorText[$href] = $txt }
        }
    }

    # mailto: links keep the address (short and useful), drop the scheme.
    $Text = [regex]::Replace($Text, '(?i)<?mailto:([^\s>]+)>?', '<$1>')

    $refs = [ordered]@{}
    $pattern = '(?i)<?((?:https?://|www\.)[^\s<>"''\]]+)>?'
    $evaluator = {
        param($m)
        $raw = $m.Groups[1].Value.TrimEnd('.', ',', ';', ':', ')', '!', '?')
        $trail = $m.Groups[1].Value.Substring($raw.Length)
        $real = Resolve-RealUrl $raw
        if ($Mode -eq "none") { return $trail }
        if ($Mode -eq "full") { return "<$real>$trail" }
        if (-not $refs.Contains($real)) { $refs[$real] = "URL-{0:000}" -f ($refs.Count + 1) }
        return "[$($refs[$real])]$trail"
    }

    if ($Mode -eq "full") {
        # Collect references for the list even in full mode.
        foreach ($m in [regex]::Matches($Text, $pattern)) {
            $raw = $m.Groups[1].Value.TrimEnd('.', ',', ';', ':', ')', '!', '?')
            $real = Resolve-RealUrl $raw
            if (-not $refs.Contains($real)) { $refs[$real] = "URL-{0:000}" -f ($refs.Count + 1) }
        }
    }
    $result.Text = [regex]::Replace($Text, $pattern, $evaluator)
    if ($Mode -ne "none") {
        $result.Links = @(foreach ($url in $refs.Keys) {
            [ordered]@{ Ref = $refs[$url]; Host = (Get-UrlHost $url); Text = $anchorText[$url]; Url = $url }
        })
    }
    return $result
}

# Characters that take no space: soft hyphen, combining grapheme joiner, zero-width space and
# joiners, direction marks, word joiner, byte order mark.
$script:InvisibleChars = '[{0}{1}{2}-{3}{4}-{5}{6}]' -f [char]0x00AD, [char]0x034F, [char]0x200B, [char]0x200F, [char]0x2060, [char]0x2064, [char]0xFEFF

# Short single-line preview for list views (links as [URL-00N], no table).
function Format-Preview {
    param([string]$Text, [int]$Length = 200)
    if (-not $Text) { return "" }
    # Newsletters pad their preview with invisible characters; drop them before collapsing spaces.
    $t = ($Text -replace $script:InvisibleChars, '' -replace '\s+', ' ').Trim()
    # Most previews hold no link; only those that do pay for the link pass.
    if ($t -match '(?i)https?://|www\.|mailto:') { $t = (Format-MailLinks -Text $t -Mode domain).Text }
    if ($t.Length -gt $Length) { $t = $t.Substring(0, $Length) + "..." }
    return $t
}

# ---------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------

$script:RuleConditionNames = @{
    0 = "Unknown"; 1 = "From"; 2 = "Subject contains"; 3 = "Account"; 4 = "Sent only to me"; 5 = "My name in To"
    6 = "Importance"; 7 = "Sensitivity"; 8 = "Flagged for action"; 9 = "My name in Cc"; 10 = "My name in To or Cc"
    11 = "My name not in To"; 12 = "Sent to"; 13 = "Body contains"; 14 = "Body or subject contains"
    15 = "Header contains"; 16 = "Recipient address contains"; 17 = "Sender address contains"; 18 = "Category"
    19 = "Out-of-office message"; 20 = "Has attachment"; 21 = "Size range"; 22 = "Date range"; 23 = "Form name"
    24 = "Document property"; 25 = "Sender in address book"; 26 = "Meeting invite or update"; 27 = "On this computer only"
    28 = "On another computer"; 29 = "Any category"; 30 = "From RSS feed"; 31 = "From any RSS feed"
}
$script:RuleActionNames = @{
    0 = "Unknown"; 1 = "Move to folder"; 2 = "Assign category"; 3 = "Delete"; 4 = "Delete permanently"; 5 = "Copy to folder"
    6 = "Forward"; 7 = "Forward as attachment"; 8 = "Redirect"; 9 = "Server reply"; 10 = "Reply with template"
    11 = "Flag for action in days"; 12 = "Flag color"; 13 = "Clear flag"; 14 = "Set importance"; 15 = "Set sensitivity"
    16 = "Print"; 17 = "Play sound"; 18 = "Start application"; 19 = "Mark read"; 20 = "Run script"; 21 = "Stop processing more rules"
    22 = "Custom action"; 23 = "New item alert"; 24 = "Desktop alert"; 25 = "Request read receipt"; 26 = "Request delivery receipt"
    27 = "Cc the message"; 28 = "Defer delivery"; 30 = "Clear categories"; 41 = "Mark as task"
}

# The store whose rules to use: -Mailbox (display name or SMTP) or the default mailbox.
function Get-RuleStore {
    param($Namespace, [string]$Mailbox = "")
    if (-not $Mailbox) { return $Namespace.DefaultStore }
    foreach ($s in $Namespace.Stores) { if ($s.DisplayName -ieq $Mailbox) { return $s } }
    throw "Mailbox '$Mailbox' not found. Mailboxes: $(@(foreach ($s in $Namespace.Stores) { $s.DisplayName }) -join '; ')"
}

function Get-StoreRules {
    param($Store)
    # The unary comma returns the Rules collection itself; without it PowerShell would unroll it
    # (an empty collection would come back as $null, and Create/Save would be lost).
    try { return , $Store.GetRules() }
    catch {
        $m = $_.Exception.Message
        if ($m -match "conflict") {
            throw "Outlook reports that rules in mailbox '$($Store.DisplayName)' are in conflict (the copy in Outlook and the copy on the server differ), so no rule can be read or changed by script until that is resolved once in Outlook: File > Manage Rules & Alerts, then choose which copy to keep."
        }
        if ($m -match "does not support rules|could not be found") { throw "Mailbox '$($Store.DisplayName)' does not support rules." }
        throw
    }
}

function Get-RuleDetail($obj, [int]$type, [bool]$isAction) {
    $d = @()
    try { if ($obj.Text) { $d += "'" + (@($obj.Text) -join "' or '") + "'" } } catch { }
    try { if ($obj.Recipients -and $obj.Recipients.Count) { $d += (@(foreach ($r in $obj.Recipients) { if ($r.Address -and $r.Address -notmatch '^/O=') { $r.Address } else { $r.Name } }) -join "; ") } } catch { }
    try { if ($obj.Categories) { $d += (@($obj.Categories) -join ", ") } } catch { }
    try { if ($isAction -and $obj.Folder) { $d += $obj.Folder.FolderPath } } catch { }
    try { if ($type -eq 6 -and -not $isAction) { $d += $script:ImportanceNames[[int]$obj.Importance] } } catch { }
    try { if ($type -eq 3 -and -not $isAction -and $obj.Account) { $d += $obj.Account.DisplayName } } catch { }
    try { if ($type -eq 25 -and $obj.AddressList) { $d += $obj.AddressList.Name } } catch { }
    try { if ($type -eq 23 -and $obj.FormName) { $d += (@($obj.FormName) -join ", ") } } catch { }
    try { if ($type -eq 17 -and $isAction -and $obj.FilePath) { $d += $obj.FilePath } } catch { }
    return ($d -join " | ")
}

# A rule as an ordered record: name, on/off, order, type, conditions, exceptions, actions.
function ConvertTo-RuleRecord {
    param($Rule)
    $conds = @(); $excs = @(); $acts = @()
    for ($i = 1; $i -le $Rule.Conditions.Count; $i++) {
        $c = $Rule.Conditions.Item($i)
        if ($c.Enabled) { $t = [int]$c.ConditionType; $conds += [ordered]@{ Type = $script:RuleConditionNames[$t]; Value = (Get-RuleDetail $c $t $false) } }
    }
    for ($i = 1; $i -le $Rule.Exceptions.Count; $i++) {
        $c = $Rule.Exceptions.Item($i)
        if ($c.Enabled) { $t = [int]$c.ConditionType; $excs += [ordered]@{ Type = $script:RuleConditionNames[$t]; Value = (Get-RuleDetail $c $t $false) } }
    }
    for ($i = 1; $i -le $Rule.Actions.Count; $i++) {
        $a = $Rule.Actions.Item($i)
        if ($a.Enabled) { $t = [int]$a.ActionType; $acts += [ordered]@{ Type = $script:RuleActionNames[$t]; Value = (Get-RuleDetail $a $t $true) } }
    }
    return [ordered]@{
        Order = [int]$Rule.ExecutionOrder; Name = $Rule.Name; Enabled = [bool]$Rule.Enabled
        Kind = $(if ([int]$Rule.RuleType -eq 1) { "send" } else { "receive" }); ClientOnly = [bool]$Rule.IsLocalRule
        Conditions = $conds; Exceptions = $excs; Actions = $acts
    }
}

function Write-RuleRecord {
    param($R, [switch]$Detailed)
    $state = if ($R.Enabled) { "ON " } else { "OFF" }
    $extra = @(); if ($R.Kind -eq "send") { $extra += "send rule" }; if ($R.ClientOnly) { $extra += "client-only" }
    Write-Host ("{0,3}. [{1}] {2}{3}" -f $R.Order, $state, $R.Name, $(if ($extra) { "  ($($extra -join ', '))" })) -ForegroundColor $(if ($R.Enabled) { "Yellow" } else { "Gray" })
    if ($Detailed) {
        foreach ($c in $R.Conditions) { Write-Host "       if:     $($c.Type)$(if ($c.Value) { ": $($c.Value)" })" }
        foreach ($c in $R.Exceptions) { Write-Host "       except: $($c.Type)$(if ($c.Value) { ": $($c.Value)" })" }
        foreach ($a in $R.Actions) { Write-Host "       then:   $($a.Type)$(if ($a.Value) { ": $($a.Value)" })" -ForegroundColor Cyan }
    }
}

# Find one rule by exact name (case-insensitive) or execution order number.
function Find-Rule {
    param($Rules, [string]$Name = "", [int]$Order = 0)
    for ($i = 1; $i -le $Rules.Count; $i++) {
        $r = $Rules.Item($i)
        if (($Name -and $r.Name -ieq $Name) -or ($Order -gt 0 -and [int]$r.ExecutionOrder -eq $Order)) { return $r }
    }
    $what = if ($Name) { "named '$Name'" } else { "at position $Order" }
    throw "No rule $what. List rules with outlook-rules-list.ps1."
}

# ---------------------------------------------------------------------------
# Composing: Outlook-native HTML, reply/forward insertion, mail builder
# ---------------------------------------------------------------------------

$script:NativeFont = "Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif"

# Plain text -> the HTML Outlook itself writes for new messages: one <div> per line,
# Aptos 11pt, black, class "elementToProof", and <div><br></div> for blank lines.
function ConvertTo-OutlookHtml {
    param([string]$Text, [string]$Font = $script:NativeFont, [string]$Size = "11pt")
    $style = "font-family: $Font; font-size: $Size; color: rgb(0, 0, 0);"
    $lines = ($Text -replace "`r", "").Split("`n")
    $sb = New-Object System.Text.StringBuilder
    foreach ($line in $lines) {
        if ($line.Trim() -eq "") { [void]$sb.Append("<div style=""$style"" class=""elementToProof""><br></div>") }
        else { [void]$sb.Append("<div style=""$style"" class=""elementToProof"">$([System.Net.WebUtility]::HtmlEncode($line))</div>") }
    }
    return $sb.ToString()
}

# Resolve the body a caller asked for into HTML (or $null for plain text).
#   -HtmlFile path | -HTML (Body is HTML) | -Native (Body is text, render Outlook-native) | text
function Get-ComposeBody {
    param([string]$Body, [switch]$HTML, [string]$HtmlFile, [switch]$Native)
    if ($HtmlFile) {
        if (-not (Test-Path -LiteralPath $HtmlFile)) { throw "HTML file not found: $HtmlFile" }
        return @{ Html = (Get-Content -LiteralPath $HtmlFile -Raw -Encoding UTF8); Text = $null }
    }
    if ($HTML) { return @{ Html = $Body; Text = $null } }
    if ($Native) { return @{ Html = (ConvertTo-OutlookHtml $Body); Text = $null } }
    return @{ Html = $null; Text = $Body }
}

# Remove the auto-signature Outlook inserts into replies/forwards (<a name="_MailAutoSig">),
# from its block up to the quoted header (<a name="_MailOriginal">). Returns the new HTML.
function Remove-AutoSignature {
    param([string]$Html)
    $sig = $Html.IndexOf("_MailAutoSig")
    if ($sig -lt 0) { return $Html }
    # Start of the run of opening tags that leads into the signature anchor.
    $start = $Html.LastIndexOf("<p", $sig)
    while ($start -gt 0) {
        $prev = $Html.LastIndexOf("<", $start - 1)
        if ($prev -ge 0 -and $Html.Substring($prev, $start - $prev) -match '^<div[^>]*>\s*$') { $start = $prev } else { break }
    }
    $orig = $Html.IndexOf("_MailOriginal")
    $end = if ($orig -gt $sig) { $Html.LastIndexOf("<div", $orig) } else { $Html.IndexOf("</body>", $sig) }
    if ($start -lt 0 -or $end -le $start) { return $Html }
    return $Html.Remove($start, $end - $start)
}

# Put the caller's HTML at the top of a reply/forward body (above signature and quoted thread),
# inside a marked block. If the block already exists (draft being updated), replace it.
function Set-ReplyBlock {
    param($Item, [string]$Html, [switch]$RemoveAutoSignature)
    $h = $Item.HTMLBody
    $block = "<!--suite-reply-start--><div id=""suite-reply"">$Html</div><!--suite-reply-end-->"
    $s = $h.IndexOf("<!--suite-reply-start-->"); $e = $h.IndexOf("<!--suite-reply-end-->")
    if ($s -ge 0 -and $e -gt $s) {
        $h = $h.Remove($s, $e + "<!--suite-reply-end-->".Length - $s).Insert($s, $block)
    } else {
        if ($RemoveAutoSignature) { $h = Remove-AutoSignature $h }
        $m = [regex]::Match($h, '<div class=WordSection1>')
        if (-not $m.Success) { $m = [regex]::Match($h, '<body[^>]*>') }
        $at = if ($m.Success) { $m.Index + $m.Length } else { 0 }
        $h = $h.Insert($at, $block)
    }
    $Item.HTMLBody = $h
}

# Apply compose options to a MailItem (new, reply, forward or existing draft).
function Set-MailFields {
    param(
        $Mail,
        [string]$To, [string]$CC, [string]$BCC, [string]$Subject,
        [string]$Account, [string]$Importance, [string]$Sensitivity,
        [switch]$ReadReceipt, [switch]$DeliveryReceipt, [string]$VotingOptions, $SendAt,
        [string[]]$Attachment = @()
    )
    if ($PSBoundParameters.ContainsKey("To") -and $To) { Set-ComProperty $Mail "To" $To }
    if ($PSBoundParameters.ContainsKey("CC") -and $CC) { Set-ComProperty $Mail "CC" $CC }
    if ($PSBoundParameters.ContainsKey("BCC") -and $BCC) { Set-ComProperty $Mail "BCC" $BCC }
    if ($Subject) { Set-ComProperty $Mail "Subject" $Subject }
    if ($Account) {
        $acct = $null
        foreach ($a in $Namespace.Accounts) {
            if ($a.SmtpAddress -ieq $Account -or $a.DisplayName -ieq $Account) { $acct = $a; break }
        }
        if (-not $acct) { throw "Account '$Account' not found. See outlook-accounts-list.ps1." }
        $Mail.SendUsingAccount = $acct
    }
    if ($Importance) { Set-ComProperty $Mail "Importance" (@{ "Low" = 0; "Normal" = 1; "High" = 2 }[$Importance]) }
    if ($Sensitivity) { Set-ComProperty $Mail "Sensitivity" (@{ "Normal" = 0; "Personal" = 1; "Private" = 2; "Confidential" = 3 }[$Sensitivity]) }
    if ($ReadReceipt) { $Mail.ReadReceiptRequested = $true }
    if ($DeliveryReceipt) { $Mail.OriginatorDeliveryReportRequested = $true }
    if ($VotingOptions) { $Mail.VotingOptions = $VotingOptions }
    if ($SendAt) { $Mail.DeferredDeliveryTime = [datetime]$SendAt }
    foreach ($f in $Attachment) {
        if (-not $f) { continue }
        if (-not (Test-Path -LiteralPath $f)) { throw "Attachment not found: $f" }
        [void]$Mail.Attachments.Add((Resolve-Path -LiteralPath $f).ProviderPath)
    }
}

# Create a new message from a script's bound parameters, then save it as a draft or send it.
# Sending is gated: without -Confirm (and with confirmation on) it previews and discards.
function Invoke-NewMail {
    param([hashtable]$P, [string]$Action = "draft", [switch]$Send, [string]$Next = "")
    $mail = Invoke-ComMethod $Outlook "CreateItem" @(0)   # 0 = mail item
    $body = Get-ComposeBody -Body $P.Body -HTML:([bool]$P.HTML) -HtmlFile $P.HtmlFile -Native:([bool]$P.Native)
    if ($body.Html) { Set-ComProperty $mail "HTMLBody" $body.Html } elseif ($null -ne $body.Text) { Set-ComProperty $mail "Body" $body.Text }
    $fields = @{}
    foreach ($k in "To", "CC", "BCC", "Subject", "Account", "Importance", "Sensitivity", "VotingOptions", "SendAt", "Attachment", "ReadReceipt", "DeliveryReceipt") {
        if ($P.ContainsKey($k) -and $null -ne $P[$k] -and "$($P[$k])" -ne "") { $fields[$k] = $P[$k] }
    }
    if ($fields.ContainsKey("Attachment")) { $fields.Attachment = @($fields.Attachment) }
    Set-MailFields -Mail $mail @fields
    Assert-OutlookRecipients $mail

    if ($Send) {
        if (-not ([bool]$P.Confirm -or -not (Test-ConfirmRequired -Action $Action))) {
            Write-ComposeSummary -Mail $mail -Title "PREVIEW (not sent)" -Json:([bool]$P.Json) -Action $Action
            if (-not $P.Json) { Approve-Action -Action $Action -Confirmed $false -What "sending" | Out-Null }
            try { $null = Invoke-ComMethod $mail "Close" @(1) } catch { }   # olDiscard
            return
        }
        $summary = Get-ComposeSummary -Mail $mail -Sent   # read before Send(): Outlook invalidates the item
        $mail.Send()
        Write-ComposeSummary -Summary $summary -Title "SENT" -Json:([bool]$P.Json) -Action $Action -Next "Find it in Sent Items: outlook-find.ps1 -Folder Sent -Days 1"
        return
    }
    $mail.Save()
    if ($P.Display) { $mail.Display() }
    Write-ComposeSummary -Mail $mail -Title "DRAFT SAVED" -Json:([bool]$P.Json) -Action $Action -Next $(if ($Next) { $Next } else { "Review in Drafts; send with outlook-send-draft.ps1 -EntryID <EntryID> -Confirm" })
}

# Read a composed message into a summary record. Senders must call this BEFORE Send(): Outlook
# invalidates the item once it is sent, and every property read afterwards comes back empty.
# -Sent leaves out the EntryID and WebLink, which belong to the draft and stop working after sending.
function Get-ComposeSummary {
    param($Mail, [switch]$Sent)
    $att = @(); foreach ($a in (Get-ComItems (Get-ComProperty $Mail "Attachments"))) { $att += Get-ComProperty $a "FileName" }
    $o = [ordered]@{
        Result = ""; Action = ""; EntryID = $(if ($Sent) { $null } else { Get-ComProperty $Mail "EntryID" }); Subject = (Get-ComProperty $Mail "Subject")
        To = (Get-ComProperty $Mail "To"); CC = (Get-ComProperty $Mail "CC"); BCC = (Get-ComProperty $Mail "BCC")
        From = (Get-ComProperty (Get-ComProperty $Mail "SendUsingAccount") "SmtpAddress")
        Format = @{ 1 = "text"; 2 = "html"; 3 = "rtf" }[[int](Get-ComProperty $Mail "BodyFormat")]
        Attachments = $att; Preview = (Format-Preview (Get-ComProperty $Mail "Body") 300)
    }
    # A read that returned nothing becomes a plain $null; Windows PowerShell 5.1 would write it as {} in JSON.
    foreach ($k in @($o.Keys)) { if ($null -eq $o[$k]) { $o[$k] = $null } }
    # A saved draft opens on the web too. A sent message has no EntryID here (it is in Sent Items).
    if ($o.EntryID) {
        $o.WebLink = ""
        try { $o.WebLink = Get-MailWebLink -Namespace (Get-ComProperty $Mail "Session") -EntryID $o.EntryID -StoreID (Get-ComProperty (Get-ComProperty $Mail "Parent") "StoreID") } catch { }
    }
    $deferred = Get-ComProperty $Mail "DeferredDeliveryTime"
    if ($deferred -and ([datetime]$deferred).Year -lt 4500) { $o.SendAt = Format-MailDateIso $deferred }
    return $o
}

# Text summary of a composed message (draft or about to send). Pass -Mail for an item that still
# exists, or -Summary (from Get-ComposeSummary, read before Send()) for one that was just sent.
function Write-ComposeSummary {
    param($Mail, [string]$Title, [string]$Original = "", [switch]$Json, [string]$Action = "", [string]$Next = "", $Summary = $null)
    $o = if ($null -ne $Summary) { $Summary } else { Get-ComposeSummary -Mail $Mail }
    $o.Result = $Title; $o.Action = $Action
    $att = @($o.Attachments | Where-Object { $_ }); $preview = $o.Preview
    $deferred = $o.SendAt
    if ($Original) { $o.InReplyTo = $Original }
    if ($Json) { Write-Json $o; return }
    Write-Host "=== $Title ===" -ForegroundColor Green
    if ($o.EntryID) { Write-Host "  EntryID: $($o.EntryID)" }
    if ($o.WebLink) { Write-Host "  WebLink: $($o.WebLink)" -ForegroundColor DarkGray }
    if ($Original) { Write-Host "  Original: $Original" -ForegroundColor DarkGray }
    Write-Host "  Subject: $($o.Subject)" -ForegroundColor Yellow
    if ($o.From) { Write-Host "  From account: $($o.From)" }
    Write-Host "  To: $($o.To)"
    if ($o.CC) { Write-Host "  CC: $($o.CC)" }
    if ($o.BCC) { Write-Host "  BCC: $($o.BCC)" }
    Write-Host "  Format: $($o.Format)"
    if ($o.SendAt) { Write-Host "  Send at: $(Format-MailDate $deferred)" -ForegroundColor Cyan }
    if ($att.Count) { Write-Host "  Attachments ($($att.Count)): $($att -join ', ')" }
    if ($preview) { Write-Host "  Preview: $preview" -ForegroundColor Gray }
    if ($Next) { Write-Host "  Next: $Next" -ForegroundColor DarkGray }
}

# ---------------------------------------------------------------------------
# Confirmation policy for irreversible or outward-facing actions
# ---------------------------------------------------------------------------

# Order of precedence:
#   1. env OUTLOOK_SUITE_REQUIRE_CONFIRM = 0 or 1
#   2. %APPDATA%\outlook-suite\config.json  { "requireConfirm": true, "actions": { "send": false } }
#   3. default: confirmation required
function Test-ConfirmRequired {
    param([Parameter(Mandatory = $true)][string]$Action)
    $envValue = $env:OUTLOOK_SUITE_REQUIRE_CONFIRM
    if ($envValue -in @("0", "false", "False")) { return $false }
    if ($envValue -in @("1", "true", "True")) { return $true }
    # .NET file calls: Join-Path / Test-Path / Get-Content cost about 20 ms the first time.
    $cfgPath = "$env:APPDATA\outlook-suite\config.json"
    if ([IO.File]::Exists($cfgPath)) {
        try {
            $cfg = [IO.File]::ReadAllText($cfgPath) | ConvertFrom-Json
            if ($cfg.actions -and $null -ne $cfg.actions.$Action) { return [bool]$cfg.actions.$Action }
            if ($null -ne $cfg.requireConfirm) { return [bool]$cfg.requireConfirm }
        } catch { }
    }
    return $true
}

# Call before an irreversible action. Returns $true when the action may run.
# When confirmation is required and -Confirm was not given, prints the preview
# footer and returns $false (the script then exits 0 without acting).
function Approve-Action {
    param([string]$Action, [bool]$Confirmed, [string]$What)
    if ($Confirmed -or -not (Test-ConfirmRequired -Action $Action)) { return $true }
    Write-Host ""
    Write-Host "PREVIEW ONLY: $What was NOT done." -ForegroundColor Yellow
    Write-Host "To do it, run the same command with -Confirm. (Confirmation for '$Action' can be turned off in %APPDATA%\outlook-suite\config.json or with OUTLOOK_SUITE_REQUIRE_CONFIRM=0.)" -ForegroundColor Gray
    return $false
}
