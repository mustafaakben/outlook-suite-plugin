param(
    [Parameter(Mandatory = $true)]
    [string]$EntryID,
    [string]$StoreID = "",
    [string[]]$Ref = @(),
    [switch]$Json
)

# Outlook Links: full URLs behind the [URL-001] references shown by other scripts.
# Numbering is computed from the message itself, so references from an earlier call
# (outlook-read-body, outlook-conversation, outlook-find previews) resolve here.
# Safe Links wrappers are decoded to the real address.
# Usage: .\outlook-links.ps1 -EntryID "00000000..."                 (all links)
# Usage: .\outlook-links.ps1 -EntryID "00000000..." -Ref URL-003     (one link)

. "$PSScriptRoot\_common.ps1"

try {
    $null = Connect-Outlook
    $email = Get-OutlookItem -Namespace $Namespace -EntryID $EntryID -StoreID $StoreID
    $html = ""; try { $html = Get-ComProperty $email "HTMLBody" } catch { }
    $body = [string](Get-ComProperty $email "Body"); $subject = [string](Get-ComProperty $email "Subject")
    $links = @((Format-MailLinks -Text $body -Html $html -Mode domain).Links)
    if ($Ref.Count -gt 0) {
        $want = @($Ref | ForEach-Object { $_ -split '[,;\s]+' } | ForEach-Object { $_.Trim('[', ']').ToUpperInvariant() } | Where-Object { $_ })
        $links = @($links | Where-Object { $want -contains $_.Ref })
        $missing = @($want | Where-Object { ($links.Ref) -notcontains $_ })
        if ($missing.Count -gt 0) { Stop-WithError "No link $($missing -join ', ') in this email (it has $(@((Format-MailLinks -Text $body -Mode domain).Links).Count) links)." }
    }
    if ($Json) { Write-Json ([ordered]@{ EntryID = [string](Get-ComProperty $email "EntryID"); Subject = $subject; Links = $links }); exit 0 }

    Write-Host "=== LINKS ===" -ForegroundColor Cyan
    Write-Host "Subject: $subject" -ForegroundColor Yellow
    if ($links.Count -eq 0) { Write-Host "No links in this email." -ForegroundColor Gray; exit 0 }
    foreach ($l in $links) {
        $t = if ($l.Text) { "  ""$($l.Text)""" } else { "" }
        Write-Host "$($l.Ref)$t"
        Write-Host "  $($l.Url)"
    }
}
catch {
    Stop-WithError $_
}
