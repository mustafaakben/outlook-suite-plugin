[CmdletBinding()]
param(
    [switch]$Json
)

# Outlook Accounts: every account in the profile (address, type, mailbox) and which one sends
# by default. Use the address with -Account in outlook-send-as / outlook-draft.
# Usage: .\outlook-accounts-list.ps1

. "$PSScriptRoot\_common.ps1"

$types = @{ 0 = "Exchange"; 1 = "IMAP"; 2 = "POP3"; 3 = "HTTP"; 4 = "EAS"; 5 = "Other" }

try {
    $null = Connect-Outlook
    $defaultStore = Get-ComProperty (Get-ComProperty $Namespace "DefaultStore") "StoreID"
    $list = @(foreach ($a in (Get-ComItems (Get-ComProperty $Namespace "Accounts"))) {
        $store = $null; try { $store = Get-ComProperty $a "DeliveryStore" } catch { }
        $type = [int](Get-ComProperty $a "AccountType")
        [ordered]@{
            DisplayName = Get-ComProperty $a "DisplayName"
            Smtp        = Get-ComProperty $a "SmtpAddress"
            Type        = $(if ($types.ContainsKey($type)) { $types[$type] } else { "Unknown" })
            Mailbox     = $(if ($store) { Get-ComProperty $store "DisplayName" } else { "" })
            Default     = [bool]($store -and (Get-ComProperty $store "StoreID") -eq $defaultStore)
        }
    })
    if ($Json) { Write-Json ([ordered]@{ count = $list.Count; accounts = $list }); exit 0 }
    Write-Host "=== OUTLOOK ACCOUNTS ===" -ForegroundColor Cyan
    $n = 0
    foreach ($a in $list) {
        $n++
        Write-Host "$n. $($a.DisplayName)$(if ($a.Default) { '  (default mailbox)' })" -ForegroundColor Yellow
        Write-Host "   Email: $($a.Smtp)   Type: $($a.Type)   Mailbox: $($a.Mailbox)"
    }
    if ($n -eq 0) { Write-Host "No accounts found." -ForegroundColor Gray }
}
catch {
    Stop-WithError $_
}
