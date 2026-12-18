#Requires -Version 5.1
<#
  PreToolUse hook for send_mail, send_meeting_invite, move_mail and delete_mail: always answers
  "ask", so the user confirms each of these calls in the permission prompt, also in auto mode.
  It names what is about to happen (sender, Bcc, attachments, recipients, subject, ...) when Outlook
  answers within a few seconds; otherwise it still answers "ask". It never decides on its own.
  The Outlook lookup runs in a separate runspace with a time limit: a modal dialog in Outlook must
  not keep the hook from answering before Claude Code's hook timeout.
  Keep this file ASCII (Windows PowerShell reads it in the ANSI code page).
#>
$ErrorActionPreference = 'Stop'
$LookupSeconds = 14 # up to ~11 s of it waits for a mailbox that is busy saving the draft (Get-OlItem); hook timeout 30 s

$lookup = {
    param([string]$tool, $toolInput)
    $ErrorActionPreference = 'Stop'
    if ($env:OUTLOOK_MCP_HOOK_TEST_DELAY_MS) { Start-Sleep -Milliseconds ([int]$env:OUTLOOK_MCP_HOOK_TEST_DELAY_MS) }
    $session = (Get-Process -Id $PID).SessionId
    # New-Object would start a hidden Outlook if none runs in this session; leave that to the user.
    if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session })) {
        return 'Outlook is not running'
    }
    $ns = (New-Object -ComObject Outlook.Application).GetNamespace('MAPI')
    # Same as Get-IdCheck in server/outlook-mcp.ps1 (test_protocol compares them): "<EntryID>-<check>" ids.
    function Get-IdCheck([string]$entry) {
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $h = $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($entry.ToUpperInvariant())) } finally { $sha.Dispose() }
        return ($h[0].ToString('X2') + $h[1].ToString('X2') + $h[2].ToString('X2'))
    }
    # The EntryID is all Outlook needs; the StoreID part of an id from before 1.4.0 is ignored (a model often
    # mis-copied it, and that alone gave "The information store could not be opened"). A draft saved a moment
    # ago may still be busy (R-10): ask the namespace, then with each open mailbox's StoreID, again every 1.5 s
    # until the lookup limit.
    function Get-OlItem([string]$id) {
        $id = $id.Trim()
        if ($id -match '^([0-9A-Fa-f]+)-([0-9A-Fa-f]{6})$') {
            $entry = $Matches[1]
            if ((Get-IdCheck $entry) -ne $Matches[2].ToUpperInvariant()) { throw 'the id was copied wrong (its check characters do not match)' }
        } elseif ($id -match '^([0-9A-Fa-f]+)(\|.*)?$') {
            $entry = $Matches[1]
        } else { throw 'not an Outlook id' }
        $last = $null
        for ($try = 1; $try -le 8; $try++) {
            try { return $ns.GetItemFromID($entry) } catch { $last = $_ }
            foreach ($s in $ns.Stores) { try { $i = $ns.GetItemFromID($entry, [string]$s.StoreID); if ($i) { return $i } } catch { } }
            # Only a busy mailbox is worth waiting for; "not found" and other errors will not change.
            if ($last.Exception.Message -notmatch 'information store could not be opened|Bilgi deposu a\u00e7\u0131lamad\u0131') { break }
            if ($try -lt 8) { Start-Sleep -Milliseconds 1500 }
        }
        throw $last
    }
    function Limit([string]$s, [int]$n) { if ($s.Length -gt $n) { $s.Substring(0, $n) + '...' } else { $s } }
    # One line of text: line breaks in a subject or name must not look like further fields of this summary.
    # Also drops invisible format and bidi characters (\p{Cf}) and the summary's own delimiters (" and |),
    # so mail text cannot fake a field or reorder what the user reads.
    function Flat([string]$s) { (($s -replace '[\x00-\x1F\x7F\u2028\u2029\p{Cf}]+', ' ') -replace '"', "'" -replace '\|', '/').Trim() }
    # A recipient list is never cut silently: what does not fit is counted.
    function Fit($items, [int]$n) {
        $items = @($items); $shown = @(); $len = 0
        foreach ($i in $items) { if ($shown.Count -and $len + $i.Length -gt $n) { break }; $shown += $i; $len += $i.Length + 2 }
        $more = $items.Count - $shown.Count
        $text = $shown -join '; '
        if ($more) { $text += " ... and $more more ($($items.Count) in total, check them in Outlook)" }
        return $text
    }
    function Smtp($r) {
        try { $ex = $r.AddressEntry.GetExchangeUser(); if ($ex -and $ex.PrimarySmtpAddress) { return [string]$ex.PrimarySmtpAddress } } catch { }
        return [string]$r.Address
    }
    # Every recipient as Name <address>, by type: a display name can claim any address, so the real one is shown,
    # and a name that holds a different address is marked.
    function Who($recipients, [int]$type) {
        $out = @()
        foreach ($r in $recipients) {
            if ($type -and $r.Type -ne $type) { continue }
            # The name is shortened on its own and loses the list's delimiters; the address is always shown whole.
            $raw = Flat $r.Name; $addr = Flat (Smtp $r)
            $name = Limit ($raw -replace '[<>;]', ' ') 60
            $mark = ''
            if ($raw -match '@' -and $addr -and $raw -notmatch [regex]::Escape($addr)) { $mark = ' [NAME DIFFERS FROM ADDRESS]' }
            if ($addr -match '[^\x20-\x7E]') { $mark += ' [NON-ASCII ADDRESS]' }
            if (-not $addr) { $out += "$(Limit ($raw -replace ';', ',') 120) [ADDRESS NOT RESOLVED]"; continue }
            $out += if ($name -and $name -ne $addr) { "$name <$addr>$mark" } else { "$addr$mark" }
        }
        return $out
    }

    switch -Regex ($tool) {
        'send_mail$' {
            $m = Get-OlItem ([string]$toolInput['draft_id'])
            $atts = @(foreach ($a in $m.Attachments) { $a.FileName })
            # Bcc, attachments and sender first: a long To list must not push them out of view.
            $parts = @()
            try { $parts += 'From: ' + $m.SendUsingAccount.SmtpAddress } catch { }
            $bcc = @(Who $m.Recipients 3); $to = @(Who $m.Recipients 1); $cc = @(Who $m.Recipients 2)
            if ($bcc.Count) { $parts += "BCC ($($bcc.Count)): " + (Fit $bcc 300) }
            if ($atts.Count) { $parts += "Attachments ($($atts.Count)): " + (Fit @(foreach ($f in $atts) { Flat $f }) 200) }
            $parts += "To ($($to.Count)): " + (Fit $to 300)
            if ($cc.Count) { $parts += "CC ($($cc.Count)): " + (Fit $cc 200) }
            # Mail text last, quoted: it is untrusted.
            $parts += 'Subject: "' + (Limit (Flat $m.Subject) 150) + '"'
            $body = Limit (Flat $m.Body) 200
            if ($body) { $parts += 'Body: "' + $body + '"' }
            return ($parts -join ' | ')
        }
        'send_meeting_invite$' {
            $e = Get-OlItem ([string]$toolInput['event_id'])
            $who = @(Who $e.Recipients 0)
            return "Start: $($e.Start) | Invitees ($($who.Count)): $(Fit $who 400) | Meeting: `"$(Limit (Flat $e.Subject) 150)`""
        }
        '(move_mail|delete_mail)$' {
            $ids = @($toolInput['ids'])
            $subjects = @(foreach ($id in ($ids | Select-Object -First 5)) { try { Limit (Get-OlItem ([string]$id)).Subject 60 } catch { '?' } })
            $more = if ($ids.Count -gt 5) { " and $($ids.Count - 5) more" } else { '' }
            $target = if ($tool -match 'delete_mail$') { 'Deleted Items' } else { [string]$toolInput['folder'] }
            return "$($ids.Count) mail(s) to '$target': $($subjects -join '; ')$more"
        }
        default { return '' }
    }
}

function ConvertFrom-JsonText([string]$text) {
    if ($PSVersionTable.PSVersion.Major -ge 7) { return (ConvertFrom-Json -InputObject $text -AsHashtable) }
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    return $ser.DeserializeObject($text)
}

$tool = ''
$summary = 'details unavailable'
try {
    $reader = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), (New-Object System.Text.UTF8Encoding($false)))
    $in = ConvertFrom-JsonText $reader.ReadToEnd()
    $tool = [string]$in['tool_name']
    $ps = [PowerShell]::Create()
    $null = $ps.AddScript($lookup).AddArgument($tool).AddArgument($in['tool_input'])
    $async = $ps.BeginInvoke()
    if ($async.AsyncWaitHandle.WaitOne($LookupSeconds * 1000)) {
        $summary = (@($ps.EndInvoke($async)) -join ' ').Trim()
        if ($ps.Streams.Error.Count) { $summary = "details unavailable: $($ps.Streams.Error[0].Exception.Message)" }
    } else {
        $summary = "details unavailable: Outlook did not answer within $LookupSeconds s (is a dialog open in Outlook?)"
    }
} catch {
    $summary = "details unavailable: $($_.Exception.Message)"
}

$action = switch -Regex ($tool) {
    'send_mail$'           { 'Outlook will SEND this draft now (cannot be undone).' }
    'send_meeting_invite$' { 'Outlook will SEND these meeting invitations now (cannot be undone).' }
    'delete_mail$'         { 'Outlook will move these mails to Deleted Items.' }
    'move_mail$'           { 'Outlook will move these mails.' }
    default                { 'Outlook will SEND or change mail now.' }
}
$out = @{
    hookSpecificOutput = @{
        hookEventName            = 'PreToolUse'
        permissionDecision       = 'ask'
        permissionDecisionReason = "$action $summary".Trim()
    }
}
$json = ConvertTo-Json -InputObject $out -Depth 5 -Compress
# ASCII-only JSON: the console code page (e.g. 857 on a Turkish system) must not mangle a subject.
$ascii = New-Object System.Text.StringBuilder
foreach ($ch in $json.ToCharArray()) {
    if ([int]$ch -lt 128) { [void]$ascii.Append($ch) }
    else { [void]$ascii.Append([char]92).Append('u').Append(([int]$ch).ToString('x4')) }
}
[Console]::Out.Write($ascii.ToString())
[Console]::Out.Flush()
# Exit even if the lookup runspace is still stuck in a COM call.
[Environment]::Exit(0)
