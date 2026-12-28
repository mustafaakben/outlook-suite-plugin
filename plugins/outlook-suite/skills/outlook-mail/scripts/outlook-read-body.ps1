[CmdletBinding()]
param(
    [string]$EntryID = "",
    [string]$MessageID = "",   # find the email by its Message-ID wherever it is now (survives moves; used when no -EntryID)
    [string]$StoreID = "",
    [int]$Index = 0,
    [int]$Days = 7,
    [ValidateSet("domain", "full", "none")]
    [string]$Links = "domain",
    [ValidateSet("text", "html")]
    [string]$Format = "text",
    [switch]$Json,
    [bool]$StripLinks = $true   # legacy: -StripLinks:$false is the same as -Links full
)

# Outlook Email Body Reader: one email in full (headers, recipients, body, attachments, links),
# with its Message-ID and WebLink (opens it in Outlook on the web).
# Links appear as [URL-001] with a reference table; full URLs: -Links full or outlook-links.ps1.
# Moving an email changes its EntryID and WebLink but not its Message-ID: -MessageID finds it
# again in any folder and returns the current EntryID and WebLink.
# Usage: .\outlook-read-body.ps1 -EntryID "00000000..."
# Usage: .\outlook-read-body.ps1 -MessageID "<abc123@example.com>"
# Usage: .\outlook-read-body.ps1 -EntryID "00000000..." -Links full
# Usage: .\outlook-read-body.ps1 -EntryID "00000000..." -Format html      (raw HTML body)

. "$PSScriptRoot\_common.ps1"
if (-not $StripLinks) { $Links = "full" }

# What Copilot stored on the email: priority, headline, reason, suggested replies.
function Write-CopilotBlock($ci) {
    if (-not ($ci.Priority -or $ci.Headline -or $ci.Reason -or $ci.SmartReplies.Count)) { return }
    Write-Host "  Copilot:" -ForegroundColor Magenta
    if ($ci.Priority) { Write-Host "    Priority: $($ci.Priority)" }
    if ($ci.Headline) { Write-Host "    Headline: $($ci.Headline)" }
    if ($ci.Reason) { Write-Host "    Reason: $($ci.Reason)" }
    $k = 0
    foreach ($s in $ci.SmartReplies) { $k++; Write-Host "    Suggested reply $k`: $s" }
}

try {
    $null = Connect-Outlook
    $email = Get-OutlookItem -Namespace $Namespace -EntryID $EntryID -MessageID $MessageID -StoreID $StoreID -Index $Index -Days $Days

    if ($Format -eq "html") {
        $rec = ConvertTo-MailRecord $email -WithRecipients
        $rec.HTMLBody = $email.HTMLBody
        $rec.Copilot = Get-CopilotInsight $email
        if ($Json) { Write-Json (ConvertTo-JsonRecord $rec); exit 0 }
        Write-MailRecord $rec -Header "=== EMAIL (HTML) ==="
        Write-CopilotBlock $rec.Copilot
        Write-Host "--- HTML BODY ---" -ForegroundColor Gray
        Write-Host $rec.HTMLBody
        Write-Host "--- END ---" -ForegroundColor Gray
        exit 0
    }

    $rec = ConvertTo-MailRecord $email -WithRecipients -WithBody -Links $Links
    $rec.Copilot = Get-CopilotInsight $email
    if ($Json) { Write-Json (ConvertTo-JsonRecord $rec); exit 0 }
    Write-MailRecord $rec -Header "=== EMAIL ===" -LinkTable
    Write-CopilotBlock $rec.Copilot
    Write-Host "--- END ---" -ForegroundColor Gray
}
catch {
    Stop-WithError $_
}
