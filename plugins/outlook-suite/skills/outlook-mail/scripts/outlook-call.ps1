# Run an Outlook suite script (mail, calendar, contacts, tasks, notes) through the warm host (fast path).
#
# Usage:
#   outlook-call.ps1 <script> [script arguments...]
#     <script> can be "find", "outlook-find", "outlook-find.ps1" or a full path.
#     Arguments are exactly what you would pass to the script itself.
#   outlook-call.ps1 --batch <requests.json>   # [{ "script": "find", "args": "-Days 1" }, ...]
#   outlook-call.ps1 --ping | --stop
#
# Examples:
#   & ./outlook-call.ps1 find -Days 7 -UnreadOnly
#   & ./outlook-call.ps1 read-body -EntryID "00000000..."
#
# Output and exit code are the same as running the script directly. The host starts
# on first use and exits after 30 idle minutes. If the host cannot be reached, the
# script runs directly in this shell instead. Under Windows PowerShell 5.1, which cannot
# open the current-user-only pipe, scripts always run directly.

$ErrorActionPreference = "Stop"
$pipeName = "outlook-suite-$($env:USERNAME)"
$here = $PSScriptRoot
$canUseHost = $PSVersionTable.PSVersion.Major -ge 7

# PowerShell also ends a single-quoted string at a curly apostrophe, so every kind is doubled.
function ConvertTo-QuotedText([string]$s) { return "'" + [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($s) + "'" }

function ConvertTo-ArgToken($t) {
    if ($t -is [bool]) { if ($t) { return '$true' } else { return '$false' } }
    if ($t -is [int] -or $t -is [long] -or $t -is [double] -or $t -is [decimal]) { return [string]$t }
    if ($t -is [array]) { return (@($t | ForEach-Object { ConvertTo-QuotedText ([string]$_) }) -join ',') }
    return (ConvertTo-QuotedText ([string]$t))
}

# Rebuild a PowerShell argument line from $args, keeping parameter names, switches,
# "-Name:value" pairs, booleans, numbers and arrays exactly as typed.
function ConvertTo-ArgLine([object[]]$tokens) {
    $parts = [System.Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $t = $tokens[$i]
        if ($t -is [string] -and $t -match '^-[A-Za-z][A-Za-z0-9_]*:$' -and $i + 1 -lt $tokens.Count) {
            $parts.Add($t + (ConvertTo-ArgToken $tokens[$i + 1])); $i++; continue
        }
        if ($t -is [string] -and $t -match '^-[A-Za-z][A-Za-z0-9_]*$') { $parts.Add($t); continue }
        $parts.Add((ConvertTo-ArgToken $t))
    }
    return ($parts -join ' ')
}

# .NET file checks here, not Test-Path / Join-Path / Get-ChildItem: the first of those cmdlets in a
# fresh PowerShell costs about 25 ms, on every call.
function Resolve-ScriptPath([string]$name) {
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($name)
    if ([IO.File]::Exists($full)) { return $full }
    $n = $name
    if ($n -notlike "*.ps1") { $n = "$n.ps1" }
    if ($n -notlike "outlook-*") { $n = "outlook-$n" }
    $p = "$here\$n"
    if ([IO.File]::Exists($p)) { return $p }
    # Calendar, contacts, tasks and notes scripts live in the sibling skills.
    $skills = [IO.Path]::GetDirectoryName([IO.Path]::GetDirectoryName($here))
    foreach ($d in [IO.Directory]::GetDirectories($skills, "outlook-*")) {
        $p = "$d\scripts\$n"
        if ([IO.File]::Exists($p)) { return $p }
    }
    throw "Unknown script '$name'. Scripts live in $here and the sibling outlook-* skills."
}

# Sends one request line (JSON text) and returns the host's answer line (JSON text).
function Send-HostLine([string]$json, [int]$timeoutMs) {
    $client = [System.IO.Pipes.NamedPipeClientStream]::new(".", $pipeName,
        [System.IO.Pipes.PipeDirection]::InOut, [System.IO.Pipes.PipeOptions]::CurrentUserOnly)
    try {
        $client.Connect($timeoutMs)
        $utf8 = [System.Text.UTF8Encoding]::new($false)
        $writer = [System.IO.StreamWriter]::new($client, $utf8, 65536, $true)
        $reader = [System.IO.StreamReader]::new($client, $utf8, $false, 65536, $true)
        $script:handedOver = $true   # from here on the host may run the request
        $writer.WriteLine($json)
        $writer.Flush()
        $line = $reader.ReadLine()
        if (-not $line) { throw "empty response from host" }
        return $line
    } finally { $client.Dispose() }
}

# Request and answer as objects (ping, stop and batch).
function Send-HostRequest($request, [int]$timeoutMs) {
    return ((Send-HostLine ($request | ConvertTo-Json -Depth 6 -Compress) $timeoutMs) | ConvertFrom-Json)
}

# A JSON string literal for $s, quotes and escapes included.
function ConvertTo-JsonText([string]$s) { return [System.Text.Json.JsonSerializer]::Serialize($s, [string]) }

function Test-HostPipe { return [System.IO.Directory]::GetFiles("\\.\pipe\") -contains "\\.\pipe\$pipeName" }

function Start-OutlookHost {
    $hostScript = Join-Path $here "outlook-host.ps1"
    # The script path is quoted: Start-Process does not do it, and the path may contain spaces.
    $started = Start-Process -FilePath (Get-Process -Id $PID).Path -WindowStyle Hidden -PassThru `
        -ArgumentList @("-NoProfile", "-NonInteractive", "-File", "`"$hostScript`"")
    $deadline = (Get-Date).AddSeconds(15)
    while ((Get-Date) -lt $deadline) {
        if (Test-HostPipe) { return $true }
        if ($started.HasExited -and $started.ExitCode -ne 0) { return $false }   # failed; do not wait
        Start-Sleep -Milliseconds 100
    }
    return $false
}

# Throws when the host cannot be used; starts it when it is not running.
function Assert-HostAvailable {
    if (-not $canUseHost) { throw "the host needs PowerShell 7 (pwsh)" }
    if (-not (Test-HostPipe)) {
        if (-not (Start-OutlookHost)) { throw "host did not start" }
    }
}

function Invoke-ViaHost($request) {
    Assert-HostAvailable
    # Connect waits while the host is busy with another request (queue).
    return Send-HostRequest $request 180000
}

$first = if ($args.Count -gt 0) { [string]$args[0] } else { "" }
if (-not $first) {
    Write-Host "Usage: outlook-call.ps1 <script> [arguments]   e.g. outlook-call.ps1 find -Days 7"
    exit 1
}

if ($first -in "--ping", "--stop", "--batch" -and -not $canUseHost) {
    Write-Output "Error: $first needs PowerShell 7 (pwsh). Run: pwsh -File outlook-call.ps1 $first ..."; exit 1
}
if ($first -eq "--ping") {
    if (-not (Test-HostPipe)) { Write-Output "host not running"; exit 1 }
    $r = Send-HostRequest @{ op = "ping" } 5000; Write-Output $r.output; exit 0
}
if ($first -eq "--stop") {
    if (-not (Test-HostPipe)) { Write-Output "host not running"; exit 0 }
    $r = Send-HostRequest @{ op = "stop" } 30000; Write-Output $r.output; exit 0
}
if ($first -eq "--batch") {
    $file = [string]$args[1]
    $items = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
    $batch = @(foreach ($i in $items) {
        @{ path = (Resolve-ScriptPath $i.script); argline = [string]$i.args; cwd = $PWD.Path; confirm = [string]$env:OUTLOOK_SUITE_REQUIRE_CONFIRM }
    })
    $resp = Invoke-ViaHost @{ batch = $batch }
    $n = 0
    foreach ($r in $resp.results) {
        $n++
        Write-Output "===== [$n] $($items[$n - 1].script) $($items[$n - 1].args)  (exit $($r.exitCode)) ====="
        Write-Output $r.output
    }
    exit ([int]$resp.exitCode)
}

$path = Resolve-ScriptPath $first
$rest = @(); if ($args.Count -gt 1) { $rest = @($args[1..($args.Count - 1)]) }   # everything after the script name
$argLine = ConvertTo-ArgLine $rest

# The usual single call builds and reads its JSON with .NET, not ConvertTo-Json / ConvertFrom-Json:
# the first cmdlet in a fresh PowerShell costs about 25 ms, and this path calls none.
try {
    Assert-HostAvailable
    $requestJson = '{"path":' + (ConvertTo-JsonText $path) + ',"argline":' + (ConvertTo-JsonText $argLine) + ',"cwd":' + (ConvertTo-JsonText $PWD.Path) + ',"confirm":' + (ConvertTo-JsonText ([string]$env:OUTLOOK_SUITE_REQUIRE_CONFIRM)) + '}'
    $answer = [System.Text.Json.JsonDocument]::Parse((Send-HostLine $requestJson 180000)).RootElement
    $output = $answer.GetProperty("output").GetString()
    $exitCode = $answer.GetProperty("exitCode").GetInt32()
} catch {
    # Never run it again once the host has it: a send could go out twice.
    if ($script:handedOver) {
        Write-Output "Error: lost contact with the Outlook host while it was running this request ($($_.Exception.Message)). It may have been done. Check in Outlook before running it again."
        exit 1
    }
    # Fallback: run directly in this shell (silently on 5.1, where that is the normal path).
    if ($canUseHost) { Write-Host "(host unavailable: $($_.Exception.Message); running directly)" -ForegroundColor DarkGray }
    $global:LASTEXITCODE = 0
    Invoke-Expression "& '$($path.Replace("'", "''"))' $argLine"
    exit ([int]$global:LASTEXITCODE)
}
if ($output) { $output }
exit $exitCode
