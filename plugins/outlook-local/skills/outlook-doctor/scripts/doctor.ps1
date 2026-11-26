#Requires -Version 5.1
<#
  Read-only health check for the outlook-local plugin. Changes nothing: reads processes, registry and
  the settings folder, and attaches only to an Outlook that already runs in this Windows session.
  Keep this file ASCII (Windows PowerShell reads it in the ANSI code page).
#>
$ErrorActionPreference = 'Continue'
$results = New-Object System.Collections.Generic.List[object]
function Add-Result([string]$status, [string]$check, [string]$detail) {
    $results.Add([pscustomobject]@{ Status = $status; Check = $check; Detail = $detail })
}

# --- platform ---
if ($env:OS -eq 'Windows_NT') { Add-Result PASS 'Windows' ([Environment]::OSVersion.VersionString) }
else { Add-Result FAIL 'Windows' 'Outlook COM exists only on Windows. Run this script with Windows PowerShell (from WSL: powershell.exe).' }
Add-Result PASS 'PowerShell' "$($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
$mode = $ExecutionContext.SessionState.LanguageMode
if ($mode -eq 'FullLanguage') { Add-Result PASS 'Language mode' 'FullLanguage' }
else { Add-Result FAIL 'Language mode' "$mode (a company policy such as AppLocker/WDAC) blocks COM. Only IT can change this." }

$server = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..\..\server\outlook-mcp.ps1'))
if (Test-Path -LiteralPath $server) { Add-Result PASS 'Server script' $server }
else { Add-Result FAIL 'Server script' "missing: $server (reinstall the plugin)" }

# --- Outlook installation and process ---
if (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application\CLSID') { Add-Result PASS 'Classic Outlook installed' 'Outlook.Application COM class is registered' }
else { Add-Result FAIL 'Classic Outlook installed' 'Outlook.Application is not registered: classic Outlook (Microsoft 365 Apps / Office) is not installed' }

$session = (Get-Process -Id $PID).SessionId
$classic = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session } | Select-Object -First 1
$otherSession = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -ne $session } | Select-Object -First 1
$newOutlook = Get-Process -Name olk -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session } | Select-Object -First 1
if ($classic) {
    $ver = try { $classic.MainModule.FileVersionInfo.ProductVersion } catch { 'version unknown' }
    Add-Result PASS 'Classic Outlook running' "OUTLOOK.EXE pid $($classic.Id), $ver"
} elseif ($newOutlook) {
    Add-Result FAIL 'Classic Outlook running' 'Only the NEW Outlook (olk.exe) runs. It has no COM API; switch back with the "New Outlook" toggle in Outlook.'
} else {
    $extra = if ($otherSession) { ' (an OUTLOOK.EXE of another Windows user/session runs, which does not count)' } else { '' }
    Add-Result FAIL 'Classic Outlook running' "OUTLOOK.EXE is not running in this session$extra. Open classic Outlook; the server never starts it."
}
if ($classic -and $newOutlook) { Add-Result WARN 'New Outlook' 'olk.exe also runs; the tools only see classic Outlook.' }

# --- COM attach (only to a running Outlook) ---
if ($classic -and $mode -eq 'FullLanguage') {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $ns = (New-Object -ComObject Outlook.Application).GetNamespace('MAPI')
        $accounts = @(foreach ($acc in $ns.Accounts) { $acc.DisplayName })
        $sw.Stop()
        Add-Result PASS 'COM access' "$($accounts.Count) account(s)"
        if ($sw.Elapsed.TotalSeconds -gt 5) {
            Add-Result WARN 'COM speed' ("took {0:N1} s: a security prompt may have been shown in Outlook" -f $sw.Elapsed.TotalSeconds)
        }
    } catch {
        Add-Result FAIL 'COM access' "$($_.Exception.Message). If Outlook and this shell run with different rights (one as administrator), run both normally."
    }
}

# --- programmatic access (security prompts) ---
$av = @(Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue)
if ($av.Count) {
    $states = foreach ($p in $av) {
        $hex = '{0:X6}' -f [int]$p.productState
        $on = $hex.Substring(2, 2) -in @('10', '11')
        $fresh = $hex.Substring(4, 2) -eq '00'
        "$($p.displayName -replace '[^\x20-\x7E]', ' '): " + $(if ($on) { 'on' } else { 'off' }) + ', ' + $(if ($fresh) { 'up to date' } else { 'out of date' })
    }
    if ($states | Where-Object { $_ -match ': on, up to date' }) { Add-Result PASS 'Antivirus status' (($states | Select-Object -Unique) -join '; ') }
    else { Add-Result WARN 'Antivirus status' ((($states | Select-Object -Unique) -join '; ') + '. Outlook may show "a program is trying to access" prompts.') }
} else {
    Add-Result WARN 'Antivirus status' 'not reported to Windows Security Center; Outlook may show security prompts'
}

$policyKeys = @(
    'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\Security'
    'HKLM:\Software\Policies\Microsoft\Office\16.0\Outlook\Security'
    'HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook\Security'
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Outlook\Security'
)
$names = 'ObjectModelGuard', 'PromptOOMSend', 'PromptOOMAddressInformationAccess', 'AdminSecurityMode'
$found = foreach ($k in $policyKeys) {
    $item = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
    if ($item) { foreach ($n in $names) { if ($null -ne $item.$n) { "$k\$n=$($item.$n)" } } }
}
if ($found) { Add-Result WARN 'Programmatic access settings' (($found -join '; ') + ' (a policy or setting controls security prompts; on a managed PC ask IT)') }
else { Add-Result PASS 'Programmatic access settings' 'no override; Outlook decides from the antivirus status' }

# --- body search ---
$ws = Get-Service -Name WSearch -ErrorAction SilentlyContinue
if ($ws -and $ws.Status -eq 'Running') { Add-Result PASS 'Windows Search' 'running (needed for search_mail body search)' }
else { Add-Result WARN 'Windows Search' 'not running: body search in search_mail will miss; subject/sender search still works' }

# --- plugin settings: the server's own parser decides, so this report cannot disagree with it ---
if (Test-Path -LiteralPath $server) {
    $env:OUTLOOK_MCP_NO_MAIN = '1'
    . $server
    Remove-Item Env:\OUTLOOK_MCP_NO_MAIN
    if (Test-Path -LiteralPath $KillSwitch) {
        Add-Result WARN 'Kill switch' "ON: $KillSwitch exists, every tool call is refused until the user deletes it"
    } else { Add-Result PASS 'Kill switch' "off ($KillSwitch does not exist)" }
    $cfg = Get-Config
    if ($cfg.problem) { Add-Result WARN 'config.json' $cfg.problem }
    elseif ($cfg.read_only) { Add-Result WARN 'Read-only mode' "ON ($ConfigFile or OUTLOOK_MCP_READ_ONLY): drafting, sending, moving and deleting are off" }
    else { Add-Result PASS 'Read-only mode' 'off' }
    if (-not $cfg.read_only) {
        if ($cfg.allow_send) { Add-Result PASS 'Sending' 'allowed (each send still needs the user''s confirmation)' }
        else { Add-Result PASS 'Sending' "off (allow_send false in $ConfigFile or OUTLOOK_MCP_ALLOW_SEND): drafts only, the user sends from Outlook" }
    }
    Add-Result PASS 'Attachment folders' ($cfg.attachment_roots -join '; ')
    Add-Result PASS 'Save folder' $cfg.save_root
}

$results | Format-Table -AutoSize -Wrap | Out-String -Width 200 | Write-Output
$fail = @($results | Where-Object { $_.Status -eq 'FAIL' }).Count
$warn = @($results | Where-Object { $_.Status -eq 'WARN' }).Count
"Result: $fail FAIL, $warn WARN"
