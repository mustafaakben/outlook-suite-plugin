param(
    [Parameter(Mandatory = $true)]
    [string]$EntryID,
    [string]$StoreID = "",
    [switch]$Raw,
    [switch]$Json
)

# Outlook Headers: the internet headers of a received email, with a short summary for checking
# where it came from and whether it is genuine: sender vs Return-Path / Reply-To, SPF / DKIM /
# DMARC results, the relay path (Received hops), Message-ID and threading headers, and
# List-Unsubscribe. -Raw prints the full header block.
# Usage: .\outlook-headers.ps1 -EntryID "00000000..."
# Usage: .\outlook-headers.ps1 -EntryID "00000000..." -Raw

. "$PSScriptRoot\_common.ps1"
$PR_TRANSPORT_MESSAGE_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"

function Get-Header([string]$all, [string]$name) {
    $vals = @()
    foreach ($m in [regex]::Matches($all, "(?im)^$([regex]::Escape($name)):[ \t]*(.*(?:\r?\n[ \t]+.*)*)")) {
        $vals += (($m.Groups[1].Value -replace '\r?\n[ \t]+', ' ').Trim())
    }
    return $vals   # callers wrap in @(); a unary comma here would nest the array
}

try {
    $null = Connect-Outlook
    $email = Get-OutlookItem -Namespace $Namespace -EntryID $EntryID -StoreID $StoreID
    $h = ""
    try { $h = [string](Invoke-ComMethod (Get-ComProperty $email "PropertyAccessor") "GetProperty" @($PR_TRANSPORT_MESSAGE_HEADERS)) } catch { }
    $itemId = Get-ComProperty $email "EntryID"; $subject = Get-ComProperty $email "Subject"
    if (-not $h) { Stop-WithError "This item has no internet headers (drafts, sent items and some internal Exchange messages have none)." }

    if ($Raw) {
        if ($Json) { Write-Json ([ordered]@{ EntryID = $itemId; Subject = $subject; Headers = $h }); exit 0 }
        Write-Host "=== HEADERS: $subject ===" -ForegroundColor Cyan
        Write-Host $h
        exit 0
    }

    $auth = (@(Get-Header $h "Authentication-Results") + @(Get-Header $h "ARC-Authentication-Results")) -join " ; "
    $pick = { param($k) if ($auth -match "(?i)\b$k=(\w+)") { $Matches[1] } else { "" } }
    $received = @(Get-Header $h "Received")
    $hops = @(foreach ($r in $received) { if ($r -match '(?i)from\s+(\S+)') { $Matches[1] } })
    [array]::Reverse($hops)
    $o = [ordered]@{
        EntryID       = $itemId
        Subject       = $subject
        From          = (@(Get-Header $h "From") -join "; ")
        ReplyTo       = (@(Get-Header $h "Reply-To") -join "; ")
        ReturnPath    = (@(Get-Header $h "Return-Path") -join "; ")
        Sender        = (@(Get-Header $h "Sender") -join "; ")
        SPF           = (& $pick "spf")
        DKIM          = (& $pick "dkim")
        DMARC         = (& $pick "dmarc")
        CompAuth      = (& $pick "compauth")
        Hops          = $received.Count
        Path          = ($hops -join " -> ")
        MessageID     = (@(Get-Header $h "Message-ID") -join "")
        InReplyTo     = (@(Get-Header $h "In-Reply-To") -join "")
        References    = (@(Get-Header $h "References") -join " ")
        ListUnsubscribe = (@(Get-Header $h "List-Unsubscribe") -join " ")
        Date          = (@(Get-Header $h "Date") -join "")
        XMailer       = (@(Get-Header $h "X-Mailer") -join "")
    }
    $warnings = @()
    # Domain of the real address: the one in <...>, not an address written inside the display name.
    $domainOf = {
        param([string]$text)
        $found = [regex]::Matches($text, '<[^<>\s]*@([\w.-]+)>')
        if ($found.Count -eq 0) { $found = [regex]::Matches($text, '@([\w.-]+)') }
        if ($found.Count) { $found[$found.Count - 1].Groups[1].Value.ToLower() } else { "" }
    }
    $sameDomain = { param($a, $b) $a -eq $b -or $a.EndsWith(".$b") -or $b.EndsWith(".$a") }
    $fromDomain = & $domainOf $o.From; $retDomain = & $domainOf $o.ReturnPath; $replyDomain = & $domainOf $o.ReplyTo
    if ($o.SPF -and $o.SPF -notmatch '^(pass|none)$') { $warnings += "SPF $($o.SPF)" }
    if ($o.DKIM -and $o.DKIM -notmatch '^(pass|none)$') { $warnings += "DKIM $($o.DKIM)" }
    if ($o.DMARC -and $o.DMARC -notmatch '^(pass|bestguesspass|none)$') { $warnings += "DMARC $($o.DMARC)" }
    if ($o.CompAuth -eq "fail") { $warnings += "Microsoft's combined check failed (compauth=fail)" }
    if ($replyDomain -and $fromDomain -and $replyDomain -ne $fromDomain) { $warnings += "Reply-To domain ($replyDomain) differs from From ($fromDomain)" }
    if ($retDomain -and $fromDomain -and -not (& $sameDomain $retDomain $fromDomain)) { $warnings += "Return-Path domain ($retDomain) differs from From ($fromDomain) (normal for mailing services)" }
    $o.Checked = [bool]($o.SPF -or $o.DKIM -or $o.DMARC)
    $o.Warnings = $warnings

    if ($Json) { Write-Json $o; exit 0 }
    Write-Host "=== HEADERS SUMMARY ===" -ForegroundColor Cyan
    foreach ($k in $o.Keys) {
        if ($k -in "Warnings", "Checked") { continue }
        $v = $o[$k]; if ("$v") { Write-Host ("  {0,-16} {1}" -f "${k}:", $v) }
    }
    if ($warnings.Count) { foreach ($w in $warnings) { Write-Host "  WARNING: $w" -ForegroundColor Yellow } }
    elseif ($o.Checked) { Write-Host "  No authentication warnings." -ForegroundColor Green }
    if (-not $o.Checked) { Write-Host "  No SPF, DKIM or DMARC results in these headers, so the sender is not verified." -ForegroundColor Yellow }
    Write-Host "Full headers: -Raw" -ForegroundColor DarkGray
}
catch {
    Stop-WithError $_
}
