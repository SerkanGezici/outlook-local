#!/usr/bin/env python3
"""Protocol, guard and unit tests that need no Outlook: safe anywhere, including CI.

Runs every check with each PowerShell found (Windows PowerShell 5.1 first, then pwsh 7). Every
server call here is refused or answered before the server touches Outlook. The settings folder is
redirected to a temporary folder, so the user's real kill switch and config stay untouched.
Run: python tests/test_protocol.py
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from mcp_client import (HOOK, ON_WSL, ROOT, SERVER, Checks, Client, launch_command, ps_env,  # noqa: E402
                        refused, run_library, server_env, shells, win_path)

READ_TOOLS = {"list_folders", "list_accounts", "list_mail", "search_mail", "read_mail", "get_thread",
              "search_contacts", "list_calendars", "list_calendar", "read_event", "free_busy"}
WRITE_TOOLS = {"create_draft", "send_mail", "mark_mail", "move_mail", "delete_mail", "create_event",
               "send_meeting_invite", "save_attachments"}
SEND_TOOLS = {"send_mail", "send_meeting_invite"}
HOOKED = {"send_mail", "send_meeting_invite", "move_mail", "delete_mail"}
DESTRUCTIVE = {"send_mail", "send_meeting_invite", "delete_mail"}

# (name, body, subject, expected kept text or None for "unchanged")
STRIP_CASES = [
    ("outlook reply", "Hi Ali,\r\nsee below.\r\n\r\n________________________________\r\nFrom: A\r\nSent: Monday\r\n"
     "To: B\r\nSubject: x\r\n\r\nold text", "RE: x", "Hi Ali,\r\nsee below."),
    ("turkish header", "Tamam.\r\n\r\nKimden: A\r\nG\u00f6nderildi: Pazartesi\r\nKime: B\r\nKonu: x\r\n\r\neski",
     "YNT: x", "Tamam."),
    ("on wrote", "Thanks!\n\nOn Mon, 1 Dec 2025 at 10:00, Ali <a@b.c> wrote:\n> old\n> older\n", "Re: x", "Thanks!"),
    ("forward without note", "\r\n\r\n________________________________\r\nFrom: A\r\nSent: ...\r\nTo: B\r\n"
     "Subject: Invoice\r\n\r\nPlease pay invoice 123 by Friday.", "FW: Invoice", None),
    ("forward subject keeps note+content", "FYI\r\n\r\nFrom: A\r\nSent: x\r\nTo: B\r\nSubject: y\r\n\r\nreal content",
     "\u0130LT: y", None),
    ("header at top only", "\r\nFrom: A\r\nSent: x\r\nTo: B\r\nSubject: y\r\n\r\nbody", "RE: y", None),
    ("flight details are not a header", "Flight details:\r\nFrom: IST\r\nDate: 1 Dec\r\nPlease book it.", "Trip", None),
    ("single > line stays", "Weight:\r\n> 100 kg\r\nok", "x", None),
    ("hr line alone stays", "Part 1\r\n______________________\r\nPart 2", "x", None),
    ("lf only never negative", "Yes.\n\nFrom: A\nSent: x\nTo: B\nSubject: y\n\nold", "RE: y", "Yes."),
    ("itinerary From/Date/To is not a header", "Hi team, the transfer is booked:\r\nFrom: Istanbul Airport\r\n"
     "Date: 12 May, 10:00\r\nTo: Hotel Hilton\r\nPlease confirm by Friday.\r\nThanks", "Transfer", None),
    ("inline answer below a quote stays", "Hello\r\n> a\r\n> b\r\nmy answer", "RE: x", None),
    ("quoted tail after inline answers", "Hi\r\n> q1\r\n> q2\r\nanswer\r\n\r\n> old\r\n> older\r\n", "RE: x",
     "Hi\r\n> q1\r\n> q2\r\nanswer"),
]

# (name, config.json content or None, env read-only, expected read_only, expect a problem)
CONFIG_CASES = [
    ("no file", None, False, False, False),
    ("read_only true", '{"read_only": true}', False, True, False),
    ("read_only false", '{"read_only": false}', False, False, False),
    ("env forces read-only", '{"read_only": false}', True, True, False),
    ("empty file", "", False, True, True),
    ("whitespace", "   \n", False, True, True),
    ("null", "null", False, True, True),
    ("array", "[]", False, True, True),
    ("typo key", '{"readOnly": true}', False, True, True),
    ("case-variant key", '{"Read_Only": false}', False, True, True),
    ("string bool", '{"read_only": "false"}', False, True, True),
    ("broken json", "{not json", False, True, True),
    ("network attachment root", '{"attachment_roots": ["\\\\\\\\server\\\\share"]}', False, True, True),
    ("whole drive save root", '{"save_root": "C:\\\\"}', False, True, True),
    ("allow_send false is not read-only", '{"allow_send": false}', False, False, False),
    ("allow_send string", '{"allow_send": "false"}', False, True, True),
    ("valid roots", '{"attachment_roots": ["C:\\\\Data\\\\Out"], "save_root": "C:\\\\Data\\\\In"}', False, False, False),
]


def protocol_checks(t, shell, manifest):
    with tempfile.TemporaryDirectory() as tmp:
        settings = Path(tmp)
        c = Client(shell, env=server_env(settings))
        try:
            init = c.initialize()["result"]
            t.check(init["serverInfo"]["name"] == "outlook-local", "initialize")
            t.check(init["serverInfo"]["version"] == manifest["version"], "server version matches plugin.json",
                    f"{init['serverInfo']['version']} != {manifest['version']}")
            t.check(init["capabilities"]["tools"].get("listChanged") is True, "listChanged capability")
            t.check("untrusted" in init["instructions"], "instructions mark mail content untrusted")

            tools = c.tools()
            t.check(set(tools) == READ_TOOLS | WRITE_TOOLS, "tools/list", str(sorted(tools)))
            for name, tool in tools.items():
                ann = tool.get("annotations", {})
                ok = (ann.get("title") and ann.get("readOnlyHint") is (name in READ_TOOLS)
                      and ann.get("destructiveHint") is (name in DESTRUCTIVE))
                t.check(ok, f"{name} annotations", json.dumps(ann))
            mcpb = ROOT.parent.parent / "mcpb" / "manifest.json"
            if mcpb.exists():
                listed = {x["name"] for x in json.loads(mcpb.read_text(encoding="utf-8"))["tools"]}
                t.check(listed == set(tools), "mcpb manifest lists exactly the server's tools", str(listed ^ set(tools)))
            t.check(set(tools["send_mail"]["inputSchema"]["properties"]) == {"confirm", "draft_id"},
                    "send_mail schema is draft-only")
            t.check(set(tools["send_meeting_invite"]["inputSchema"]["properties"]) == {"confirm", "event_id"},
                    "send_meeting_invite schema is id-only")

            # Send guards answer before Outlook is touched.
            for tool, id_name in (("send_mail", "draft_id"), ("send_meeting_invite", "event_id")):
                _, err = c.call(tool, **{id_name: "x"})
                t.check(refused(err, "confirm must be true"), f"{tool} without confirm refused", err or "")
                for bad in (False, [True], [False], [], 1, "true", None):
                    _, err = c.call(tool, confirm=bad, **{id_name: "x"})
                    t.check(refused(err, "confirm must be true"), f"{tool} confirm={bad!r} refused", err or "")
                _, err = c.call(tool, confirm=True, body="changed", **{id_name: "x"})
                t.check(refused(err, "Unknown argument"), f"{tool} extra fields refused", err or "")
                _, err = c.call(tool, confirm=True)
                t.check(refused(err, f"{id_name} is required"), f"{tool} without id refused", err or "")
                # Case variants: the hook reads the exact key, so the server must not accept another one.
                _, err = c.call(tool, confirm=True, **{id_name: "BENIGN", id_name.upper(): "EVIL"})
                t.check(refused(err, "Unknown argument"), f"{tool} case-variant id key refused", err or "")
                _, err = c.call(tool, Confirm=True, **{id_name: "x"})
                t.check(refused(err, "Unknown argument"), f"{tool} 'Confirm' refused", err or "")
            _, err = c.call("move_mail", ids=["x"], folder="inbox", FOLDER="junk")
            t.check(refused(err, "Unknown argument"), "move_mail case-variant folder key refused", err or "")
            _, err = c.call("list_mail", foo=1)
            t.check(refused(err, "Unknown argument"), "unknown argument refused", err or "")
            extra = {"mark_mail": {"read": True}, "move_mail": {"folder": "inbox"}, "delete_mail": {}}
            for tool, more in extra.items():
                _, err = c.call(tool, ids=[], **more)
                t.check(refused(err, "ids is required"), f"{tool} with empty ids refused", err or "")
                _, err = c.call(tool, ids=[f"id{i}" for i in range(51)], **more)
                t.check(refused(err, "at most 50"), f"{tool} with 51 ids refused", err or "")
            _, err = c.call("mark_mail", ids=["x"])
            t.check(refused(err, "nothing to change"), "mark_mail without a change refused", err or "")
            _, err = c.call("mark_mail", ids=["x"], flag="red")
            t.check(refused(err, "flag must be"), "mark_mail bad flag refused", err or "")
            _, err = c.call("no_such_tool")
            t.check(refused(err, "Unknown tool"), "unknown tool -> isError", err or "")

            # Read-only mode hides and refuses every write tool.
            cfg = settings / "config.json"
            cfg.write_text('{"read_only": true}', encoding="utf-8")
            t.check(set(c.tools()) == READ_TOOLS, "read_only hides write tools")
            for tool in sorted(WRITE_TOOLS):
                _, err = c.call(tool)
                t.check(refused(err, "read-only"), f"read_only refuses {tool}", err or "")
            for name in ("send_maİl", "DELETE_MAİL", "Send_Mail", "send_mail "):
                _, err = c.call(name)
                t.check(refused(err, "Unknown tool"), f"read_only: look-alike tool name {name!r} unknown", err or "")
            cfg.write_text('{"readOnly": false}', encoding="utf-8")
            _, err = c.call("create_draft", to="a@example.com", subject="x")
            t.check(refused(err, "unknown setting"), "bad config refuses writes and says why", err or "")
            cfg.unlink()
            t.check(set(c.tools()) == READ_TOOLS | WRITE_TOOLS, "write tools back after config removed")

            # list_changed: announced once, after the next message following the change.
            changed = "notifications/tools/list_changed"
            c.collect_notes(1)
            c.notes.clear()
            cfg.write_text('{"read_only": true}', encoding="utf-8")
            c.send("ping")
            notes = [n["method"] for n in c.collect_notes()]
            t.check(notes == [changed], "list_changed after read-only on", str(notes))
            c.notes.clear()
            c.send("ping")
            t.check(not c.collect_notes(1), "list_changed sent once")
            t.check(set(c.tools()) == READ_TOOLS, "tools/list after list_changed")
            cfg.unlink()
            c.send("ping")
            notes = [n["method"] for n in c.collect_notes()]
            t.check(notes == [changed], "list_changed after read-only off", str(notes))
            c.tools()

            # allow_send=false: only the two send tools go away; drafting and the rest stay.
            c.collect_notes(1)
            c.notes.clear()
            cfg.write_text('{"allow_send": false}', encoding="utf-8")
            c.send("ping")
            notes = [n["method"] for n in c.collect_notes()]
            t.check(notes == [changed], "list_changed after allow_send off", str(notes))
            t.check(set(c.tools()) == (READ_TOOLS | WRITE_TOOLS) - SEND_TOOLS, "allow_send=false hides only the send tools")
            for tool, id_name in (("send_mail", "draft_id"), ("send_meeting_invite", "event_id")):
                _, err = c.call(tool, confirm=True, **{id_name: "x"})
                t.check(refused(err, "Sending is switched off"), f"allow_send=false refuses {tool}", err or "")
            # A bad attachment path is refused inside create_draft before Outlook is touched: that
            # shows the handler ran instead of an allow_send refusal.
            _, err = c.call("create_draft", to="a@example.com", subject="x", attachments=["x.txt"])
            t.check(refused(err, "use an absolute"), "allow_send=false still lets create_draft run", err or "")
            cfg.write_text('{"allow_send": false, "read_only": true}', encoding="utf-8")
            t.check(set(c.tools()) == READ_TOOLS, "read_only wins over allow_send")
            cfg.write_text('{"allow_send": "no"}', encoding="utf-8")
            _, err = c.call("create_draft", to="a@example.com", subject="x")
            t.check(refused(err, "allow_send must be true or false"), "allow_send with a wrong type forces read-only", err or "")
            cfg.unlink()
            c.send("ping")
            c.collect_notes()
            t.check(set(c.tools()) == READ_TOOLS | WRITE_TOOLS, "send tools back after allow_send removed")

            # Kill switch.
            (settings / "DISABLED").touch()
            _, err = c.call("list_folders")
            t.check(refused(err, "disabled by the user"), "DISABLED blocks every tool", err or "")
            (settings / "DISABLED").unlink()

            # JSON-RPC robustness and non-ASCII round trip.
            bad = c.send("no/such/method")
            t.check(bad.get("error", {}).get("code") == -32601, "unknown method -> -32601")
            c.write_raw("{broken")
            t.check(c.readline().get("error", {}).get("code") == -32700, "bad JSON -> -32700")
            c.write_raw("5")
            t.check(c.readline().get("error", {}).get("code") == -32600, "non-object line -> -32600")
            _, err = c.call("mark_mail", ids=["x"], flag="\u015fey")
            t.check(refused(err, "flag must be"), "non-ASCII argument handled")
            t.check(c.send("ping").get("result") == {}, "server alive after bad lines")
        finally:
            c.close()
        # The Desktop extension passes its read-only switch as "true"/"false" in the environment.
        for var, value, want in (("OUTLOOK_MCP_READ_ONLY", "true", READ_TOOLS),
                                 ("OUTLOOK_MCP_READ_ONLY", "false", READ_TOOLS | WRITE_TOOLS),
                                 ("OUTLOOK_MCP_ALLOW_SEND", "false", (READ_TOOLS | WRITE_TOOLS) - SEND_TOOLS),
                                 ("OUTLOOK_MCP_ALLOW_SEND", "true", READ_TOOLS | WRITE_TOOLS)):
            c = Client(shell, env=server_env(settings, **{var: value}))
            try:
                c.initialize()
                t.check(set(c.tools()) == want, f"{var}={value}")
            finally:
                c.close()
        # The environment can only make things stricter: config allow_send=true does not undo it.
        (settings / "config.json").write_text('{"allow_send": true}', encoding="utf-8")
        c = Client(shell, env=server_env(settings, OUTLOOK_MCP_ALLOW_SEND="false"))
        try:
            c.initialize()
            t.check(not (set(c.tools()) & SEND_TOOLS), "OUTLOOK_MCP_ALLOW_SEND=false beats config allow_send=true")
        finally:
            c.close()
            (settings / "config.json").unlink()


# A fake folder for search_mail: content-indexer restrictions fail unless the store is indexed (R-13).
SEARCH_MOCK = r"""
    $st = @{ filters = @(); indexed = $false; ciBroken = $false }
    function New-Coll($list) {
        $c = [pscustomobject]@{ list = @($list); pos = 0 }
        $c | Add-Member ScriptMethod Sort { }
        $c | Add-Member ScriptMethod GetFirst { $this.pos = 0; if ($this.list.Count) { $this.list[0] } else { $null } }
        $c | Add-Member ScriptMethod GetNext { $this.pos++; if ($this.pos -lt $this.list.Count) { $this.list[$this.pos] } else { $null } }
        $c | Add-Member ScriptMethod Restrict {
            param($f)
            $st.filters += $f
            if ($f -match "ci_(startswith|phrasematch) '([^']*)'") {
                if (-not $st.indexed -or $st.ciBroken) { throw 'Restriction cannot use content indexer keywords. Instant search is not enabled for this store.' }
                $w = $Matches[2]; return New-Coll @($this.list | Where-Object { $_.Subject -like "*$w*" -or $_.Body -like "*$w*" })
            }
            $l = $this.list
            if ($f -match "datereceived`" >= '([^']+)'") { $d = [datetime]$Matches[1]; $l = @($l | Where-Object { $_.ReceivedTime.ToUniversalTime() -ge $d }) }
            if ($f -match "datereceived`" < '([^']+)'") { $d = [datetime]$Matches[1]; $l = @($l | Where-Object { $_.ReceivedTime.ToUniversalTime() -lt $d }) }
            if ($f -notmatch 'subject' -and $f -match "displayto`" LIKE '%([^%]*)%'") { $w = $Matches[1]; $l = @($l | Where-Object { $_.To -like "*$w*" }) }
            if ($f -match "subject`" LIKE '%([^%]*)%'") { $w = $Matches[1]; $l = @($l | Where-Object { $_.Subject -like "*$w*" }) }
            return New-Coll $l
        }
        $c
    }
    $mails = @(
        [pscustomobject]@{ EntryID = 'A'; ReceivedTime = (Get-Date).AddDays(-1); Subject = 'alpha offer'; Body = 'x'; SenderName = 's'; SenderEmailAddress = 's@x'; To = 't' },
        [pscustomobject]@{ EntryID = 'B'; ReceivedTime = (Get-Date).AddDays(-1); Subject = 'other'; Body = 'the ALPHA plan'; SenderName = 's'; SenderEmailAddress = 's@x'; To = 't' },
        [pscustomobject]@{ EntryID = 'C'; ReceivedTime = (Get-Date).AddDays(-1); Subject = 'none'; Body = 'nothing'; SenderName = 's'; SenderEmailAddress = 's@x'; To = 't'
                              Recipients = @([pscustomobject]@{ Name = 'Sam'; Address = 'sam@example.com' }) })
    $folder = [pscustomobject]@{ Items = (New-Coll $mails); Store = [pscustomobject]@{ IsInstantSearchEnabled = $false } }
    function Resolve-Folder($p) { $folder }
    function Assert-MailFolder($f) { }
    function Get-SearchFolders($root, $recurse) { , @($folder) }
    function Get-AllMailFolders { , @($folder) }
    function Get-FolderPath($f) { 'Store/Inbox' }
    function Get-MailSummary($i) { [ordered]@{ id = $i.EntryID; subject = $i.Subject; from_email = 's@x'; received = '2026-12-18 10:00' } }
    $out = [ordered]@{}
    foreach ($case in @(
        @('off', $false, $false, @{ query = 'alpha' }, 20000),
        @('on', $true, $false, @{ query = 'alpha' }, 20000),
        @('broken', $true, $true, @{ query = 'alpha' }, 20000),
        @('budget', $false, $false, @{ query = 'alpha' }, 0),
        @('bodyop', $false, $false, @{ query = 'body:plan' }, 20000),
        @('subject_only', $false, $false, @{ query = 'alpha'; fields = 'subject' }, 20000),
        @('range', $false, $false, @{ query = ''; date_from = (Get-Date).AddDays(-3).ToString('yyyy-MM-dd'); date_to = (Get-Date).ToString('yyyy-MM-dd') }, 20000),
        @('bad_range', $false, $false, @{ query = 'x'; date_from = '2026-12-10'; date_to = '2026-12-01' }, 20000),
        @('empty', $false, $false, @{ query = '' }, 20000),
        @('to_addr', $true, $false, @{ query = 'to:sam@example.com' }, 20000))) {
        $st.filters = @(); $st.indexed = $case[1]; $st.ciBroken = $case[2]; $folder.Store.IsInstantSearchEnabled = $case[1]
        $BodyScanBudgetMs = $case[4]
        $r = try { Invoke-SearchMail $case[3] } catch { 'ERR ' + $_.Exception.Message }
        $out[$case[0]] = if ($r -is [string]) { $r } else {
            [ordered]@{ ids = @($r.mails | ForEach-Object { $_.id } | Sort-Object); skipped = $r.skipped_folders.Count
                        body = $r.body_search; note = $r.note; filters = @($st.filters) } }
    }
    $out"""


def unit_checks(t, shell):
    # Remove-QuotedText edge cases (found in review).
    res = run_library(shell, "foreach ($c in $data) { , (Remove-QuotedText $c.body $c.subject) }",
                      [{"body": b, "subject": s} for _, b, s, _ in STRIP_CASES])
    if isinstance(res, dict):
        res = [res]
    for (name, body, _, expected), r in zip(STRIP_CASES, res):
        want = body if expected is None else expected
        t.check(r["text"] == want and r["removed"] >= 0 and r["removed"] == len(body) - len(r["text"]),
                f"strip_quoted: {name}", json.dumps(r)[:300])

    # Get-ThreadHint: mails of one conversation are named so a client reads only the newest.
    mails = [{"conversation_id": "A", "conversation_topic": "tekinyer maliyet"},
             {"conversation_id": "B", "conversation_topic": "other"},
             {"conversation_id": "A", "conversation_topic": "tekinyer maliyet"},
             {"conversation_id": "", "conversation_topic": "imap"},
             {"conversation_id": "", "conversation_topic": "imap"}]
    res = run_library(shell, """
        $m = @(foreach ($x in $data) { [ordered]@{ conversation_id = $x.conversation_id; conversation_topic = $x.conversation_topic } })
        [ordered]@{ hint = Get-ThreadHint $m; none = Get-ThreadHint @($m[0], $m[1]) }""", mails)
    t.check("mails 1, 3 are one thread ('tekinyer maliyet'): read_mail only mail 1" in (res["hint"] or "")
            and "mails 4, 5 are one thread ('imap')" in res["hint"] and res["none"] is None,
            "thread_hint groups mails by conversation", json.dumps(res)[:300])

    # Format-UnreadHint: list_mail unread_only with no result names where unread mail is (never a silent 0).
    others = [{"folder": f"Store/F{i}", "unread": 20 - i} for i in range(12)]
    res = run_library(shell, """
        $o = @(foreach ($x in $data) { [ordered]@{ folder = $x.folder; unread = $x.unread } })
        [ordered]@{ none = Format-UnreadHint 0 $false @(); old = Format-UnreadHint 3 $true @()
                    filter = Format-UnreadHint 3 $false @(); others = Format-UnreadHint 0 $false $o
                    one = Format-UnreadHint 0 $false @($o[0]) }""", others)
    t.check(res["none"] == "No unread mail in any mail folder." and "3 unread mails older than since_days" in res["old"]
            and "search_mail read:no" in res["filter"]
            and "Store/F0 (20); Store/F1 (19)" in res["others"] and "and 2 more folders" in res["others"]
            and "Store/F10" not in res["others"] and "more folders" not in res["one"]
            and "list_mail folder=<path>" in res["one"], "list_mail unread hint names other folders", json.dumps(res)[:400])

    # Test-TransientComError: a dead connection (restarted Outlook) or a store not open yet; nothing else.
    res = run_library(shell, """
        $o = [pscustomobject]@{}
        $o | Add-Member ScriptMethod Boom { throw [System.Runtime.InteropServices.COMException]::new('x', -2147417848) }
        $wrapped = try { $o.Boom() } catch { $_ }
        [ordered]@{
            rpc = Test-TransientComError ([System.Runtime.InteropServices.COMException]::new('The RPC server is unavailable. (Exception from HRESULT: 0x800706BA)', -2147023174))
            disconnected = Test-TransientComError $wrapped
            failed = Test-TransientComError ([System.Runtime.InteropServices.COMException]::new('The remote procedure call failed.', -2147023170))
            store_en = Test-TransientComError ([Exception]::new('The information store could not be opened.'))
            store_tr = Test-TransientComError ([Exception]::new("Bilgi deposu a$([char]0xE7)$([char]0x131)lamad$([char]0x131)."))
            not_found = Test-TransientComError ([System.Runtime.InteropServices.COMException]::new('The operation failed. An object could not be found.', -2147221233))
            plain = Test-TransientComError ([Exception]::new('id is required'))
        }""")
    t.check(res == {"rpc": True, "disconnected": True, "failed": True, "store_en": True, "store_tr": True,
                    "not_found": False, "plain": False}, "transient COM errors are recognised", json.dumps(res))

    # Item ids (v1.4.0): "<EntryID>-<6 check characters>". A mis-copied id fails as one; ids from before 1.4.0
    # ("<EntryID>|<StoreID>", or a bare EntryID) still work and their StoreID part is ignored, mis-copied or not.
    res = run_library(shell, """
        $item = [pscustomobject]@{ EntryID = '00AB12' }
        $good = Get-ItemId $item
        $out = [ordered]@{ id = $good; check = Get-IdCheck '00ab12' }
        $flipEntry = '00AB13-' + $good.Split('-')[1]
        $flipCheck = '00AB12-' + $(if ($good.EndsWith('0')) { $good.Substring(0, $good.Length - 1) + '1' } else { $good.Substring(0, $good.Length - 1) + '0' }).Split('-')[1]
        foreach ($case in @(@('good', $good), @('lower', $good.ToLowerInvariant()), @('spaces', " $good "),
                            @('flip_entry', $flipEntry), @('flip_check', $flipCheck), @('cut_check', $good.Substring(0, $good.Length - 1)),
                            @('legacy', '00AB12|00CD'), @('legacy_bad_store', '00AB12|0C0'), @('legacy_cut', '00AB12|'), @('legacy_letters', '00AB12|00CJ0m'),
                            @('bare', '00AB12'), @('junk', 'hello-world'), @('empty', ''))) {
            $out[$case[0]] = try { $r = ConvertFrom-ItemId $case[1]; "$($r.entry)/$($r.checked)" } catch { 'ERR ' + $_.Exception.Message }
        }
        $out""")
    import hashlib
    want_check = hashlib.sha256(b"00AB12").hexdigest()[:6].upper()
    t.check(res["id"] == f"00AB12-{want_check}" and res["check"] == want_check,
            "Get-ItemId is EntryID-check, the check is the first 3 bytes of SHA-256 (any case in)", json.dumps(res)[:300])
    t.check(res["good"] == "00AB12/True" and res["lower"] == "00ab12/True" and res["spaces"] == "00AB12/True",
            "a well-copied id opens (any case, spaces trimmed)", json.dumps(res)[:400])
    t.check(all(res[k].startswith("ERR id not found: it was copied wrong") and "list_mail" in res[k]
                for k in ("flip_entry", "flip_check")),
            "a mis-copied id (EntryID or check) is named as copied wrong", json.dumps(res)[:600])
    t.check(res["cut_check"].startswith("ERR id not found") and res["junk"].startswith("ERR id not found: it is not an Outlook id")
            and res["empty"] == "ERR id is required", "a cut or foreign id is refused", json.dumps(res)[:600])
    t.check(res["legacy"] == res["legacy_bad_store"] == res["legacy_cut"] == res["legacy_letters"] == res["bare"] == "00AB12/False",
            "ids from before 1.4.0 still work; their StoreID part is ignored", json.dumps(res)[:600])

    # Get-ItemById: a dead connection or "information store could not be opened" reconnects and asks once more;
    # a mailbox that stays busy is asked again after 1.5 s and 3 s; any other error is "not found" at once.
    res = run_library(shell, """
        $st = @{ calls = 0; resets = 0; fail = @(); waits = @() }
        function Reset-OutlookConnection($why) { $st.resets++ }
        function Wait-Store([int]$ms) { $st.waits += $ms }
        function Get-Namespace {
            $ns = [pscustomobject]@{}
            $ns | Add-Member ScriptMethod GetItemFromID {
                $st.calls++
                if ($st.calls -le $st.fail.Count) { throw $st.fail[$st.calls - 1] }
                'item:' + $args[0] + '/' + $args.Count
            }
            $ns
        }
        $store = 'The information store could not be opened.'
        $out = [ordered]@{}
        foreach ($case in @(
            @('store_once', @($store)),
            @('rpc_once', @('The RPC server is unavailable. (Exception from HRESULT: 0x800706BA)')),
            @('store_twice', @($store, $store)),
            @('store_always', @($store, $store, $store, $store, $store)),
            @('rpc_twice', @('RPC unavailable (0x800706BA)', 'RPC unavailable (0x800706BA)')),
            @('not_found', @('Could not open the item.')))) {
            $st.calls = 0; $st.resets = 0; $st.waits = @(); $st.fail = $case[1]
            $r = try { Get-ItemById ('00AB-' + (Get-IdCheck '00AB')) } catch { 'ERR ' + $_.Exception.Message }
            $out[$case[0]] = [ordered]@{ result = $r; calls = $st.calls; resets = $st.resets; waits = @($st.waits) }
        }
        $out""")
    t.check(res["store_once"] == {"result": "item:00AB/1", "calls": 2, "resets": 1, "waits": []}
            and res["rpc_once"] == {"result": "item:00AB/1", "calls": 2, "resets": 1, "waits": []},
            "Get-ItemById reconnects once and succeeds, by EntryID alone", json.dumps(res)[:500])
    t.check(res["store_twice"] == {"result": "item:00AB/1", "calls": 3, "resets": 1, "waits": [1500]},
            "Get-ItemById asks again after a wait while the mailbox is busy", json.dumps(res)[:600])
    t.check(res["store_always"]["result"].startswith("ERR Outlook could not open this item right now")
            and "The id is intact" in res["store_always"]["result"] and "id not found" not in res["store_always"]["result"]
            and res["store_always"]["calls"] == 4 and res["store_always"]["waits"] == [1500, 3000],
            "a busy mailbox is not called a wrong id; two waits (1.5 s, 3 s) at most", json.dumps(res)[:700])
    t.check(res["rpc_twice"]["calls"] == 2 and "0x800706BA" in res["rpc_twice"]["result"]
            and "id not found" not in res["rpc_twice"]["result"]
            and res["not_found"] == {"result": res["not_found"]["result"], "calls": 1, "resets": 0, "waits": []}
            and res["not_found"]["result"].startswith("ERR id not found (Outlook: ")
            and "Could not open the item." in res["not_found"]["result"] and "no open mailbox has this item" in res["not_found"]["result"],
            "a dead connection is not called a wrong id; a missing item is named at once", json.dumps(res)[:600])

    # Get-ItemById falls back to the namespace with each open mailbox's StoreID (Outlook's Store has no
    # GetItemFromID) when the EntryID-only lookup keeps answering with a store error.
    res = run_library(shell, """
        $st = @{ one = 0; two = 0; resets = 0; waits = @(); oneFail = 99; twoFail = 99 }
        function Reset-OutlookConnection($why) { $st.resets++ }
        function Wait-Store([int]$ms) { $st.waits += $ms }
        function Get-Namespace {
            $ns = [pscustomobject]@{ Stores = @([pscustomobject]@{ StoreID = '00EF' }, [pscustomobject]@{ StoreID = '00CD' }) }
            $ns | Add-Member ScriptMethod GetItemFromID {
                if ($args.Count -eq 2) {
                    $st.two++
                    if ($args[1] -ne '00CD' -or $st.two -le $st.twoFail) { throw 'The information store could not be opened.' }
                    return 'store:' + $args[0] + '@' + $args[1]
                }
                $st.one++
                if ($st.one -le $st.oneFail) { throw 'The information store could not be opened.' }
                'item:' + $args[0]
            }
            $ns
        }
        $out = [ordered]@{}
        foreach ($case in @(@('via_store', 99, 0), @('legacy_busy', 99, 99))) {
            $st.one = 0; $st.two = 0; $st.resets = 0; $st.waits = @(); $st.oneFail = $case[1]; $st.twoFail = $case[2]
            $id = if ($case[0] -eq 'legacy_busy') { '00AB|00CD' } else { '00AB-' + (Get-IdCheck '00AB') }
            $r = try { Get-ItemById $id } catch { 'ERR ' + $_.Exception.Message }
            $out[$case[0]] = [ordered]@{ result = $r; one = $st.one; two = $st.two; resets = $st.resets; waits = @($st.waits) }
        }
        $out""")
    t.check(res["via_store"]["result"] == "store:00AB@00CD" and res["via_store"]["one"] == 2 and res["via_store"]["resets"] == 1,
            "Get-ItemById opens the item with an open mailbox's StoreID when the EntryID-only lookup keeps failing",
            json.dumps(res)[:600])
    t.check(res["legacy_busy"]["result"].startswith("ERR Outlook could not open this item right now")
            and "intact" not in res["legacy_busy"]["result"] and res["legacy_busy"]["one"] == 4,
            "an old id without check characters is not claimed intact", json.dumps(res)[:600])

    # search_mail without a usable Windows Search index (R-13): the folder is never skipped. Headers are searched in
    # every mail, the body of the newest mails is read within a time budget, and the result says what was covered.
    res = run_library(shell, SEARCH_MOCK)
    t.check(res["off"]["ids"] == ["A", "B"] and res["off"]["skipped"] == 0
            and res["off"]["body"] == {"index": "off", "mails_scanned": 3, "complete": True, "body_searched_since": None}
            and "all 3 mails were searched" in res["off"]["note"],
            "search_mail without the index finds header and body matches and says all mails were read", json.dumps(res["off"])[:500])
    t.check(res["on"]["ids"] == ["A", "B"] and res["on"]["body"] is None and res["on"]["skipped"] == 0,
            "search_mail with the index uses it (no scan)", json.dumps(res["on"])[:500])
    t.check(res["broken"]["ids"] == ["A", "B"] and res["broken"]["skipped"] == 0 and res["broken"]["body"]["index"] == "off",
            "search_mail falls back to the scan when the index cannot answer", json.dumps(res["broken"])[:500])
    t.check(res["budget"]["ids"] == ["A"] and res["budget"]["body"] == {"index": "off", "mails_scanned": 0, "complete": False, "body_searched_since": None}
            and "only in the newest 0 mails" in res["budget"]["note"] and "incomplete" in res["budget"]["note"],
            "a spent scan budget keeps the header matches and says the body search is incomplete", json.dumps(res["budget"])[:500])
    t.check(res["bodyop"]["ids"] == ["B"], "body: term is matched by the scan without the index", json.dumps(res["bodyop"])[:400])
    t.check(res["subject_only"]["ids"] == ["A"] and res["subject_only"]["body"] is None,
            "a header-only search needs no index and no scan", json.dumps(res["subject_only"])[:400])
    rng = res["range"]
    t.check(isinstance(rng, dict) and rng["ids"] == ["A", "B", "C"]
            and any(">= '20" in f and "< '20" in f for f in rng["filters"]),
            "date_from/date_to alone list the mails of that range (date_to includes its day)", json.dumps(rng)[:500])
    t.check(res["to_addr"]["ids"] == ["C"] and res["to_addr"]["body"]["index"] == "on"
            and "Recipient addresses" in res["to_addr"]["note"],
            "to:<address> is matched in the recipients of each mail (also with the index on)", json.dumps(res["to_addr"])[:500])
    t.check(res["bad_range"] == "ERR date_from must be before date_to" and res["empty"] == "ERR query is required",
            "a reversed range or no terms is refused", json.dumps([res["bad_range"], res["empty"]]))

    # Invoke-Tool: a read tool is repeated once after a dead connection; a write tool only if it changed nothing.
    with tempfile.TemporaryDirectory() as tmp:
        res = run_library(shell, """
            $ConfigFile = Join-Path $data.dir 'config.json'; $KillSwitch = Join-Path $data.dir 'DISABLED'
            $st = @{ runs = 0; resets = 0 }
            function Reset-OutlookConnection($why) { $st.resets++ }
            $out = [ordered]@{}
            foreach ($case in @(
                @('read_mail', 'read_once', 1, $false, $false), @('read_mail', 'read_twice', 2, $false, $false),
                @('read_mail', 'read_other', 0, $false, $true),
                @('move_mail', 'write_before', 1, $false, $false), @('send_mail', 'write_after', 1, $true, $false))) {
                $st.runs = 0; $st.resets = 0
                $st.failTimes = $case[2]; $st.started = $case[3]; $st.other = $case[4]
                $Handlers[$case[0]] = {
                    param($a)
                    $st.runs++
                    if ($st.started) { Start-Write }
                    if ($st.other) { throw 'id is required' }
                    if ($st.runs -le $st.failTimes) { throw 'The RPC server is unavailable. (Exception from HRESULT: 0x800706BA)' }
                    @{ ok = $true }
                }
                $targs = if ($case[0] -eq 'read_mail') { @{ id = '00AB' } }
                         elseif ($case[0] -eq 'move_mail') { @{ ids = @('00AB'); folder = 'x' } }
                         else { @{ draft_id = '00AB'; confirm = $true } }
                $r = Invoke-Tool @{ name = $case[0]; arguments = $targs }
                $out[$case[1]] = [ordered]@{ error = [bool]$r.isError; text = $r.content[0].text; runs = $st.runs; resets = $st.resets }
            }
            $out""", {"dir": win_path(Path(tmp))})
    t.check(res["read_once"]["error"] is False and res["read_once"]["runs"] == 2 and res["read_once"]["resets"] == 1,
            "read tool is repeated once after a dead connection", json.dumps(res["read_once"]))
    t.check(res["read_twice"]["error"] is True and res["read_twice"]["runs"] == 2,
            "read tool is not repeated a second time", json.dumps(res["read_twice"]))
    t.check(res["read_other"]["error"] is True and res["read_other"]["runs"] == 1 and res["read_other"]["resets"] == 0,
            "ordinary errors are not repeated", json.dumps(res["read_other"]))
    t.check(res["write_before"]["error"] is False and res["write_before"]["runs"] == 2,
            "write tool that changed nothing yet is repeated once", json.dumps(res["write_before"]))
    t.check(res["write_after"]["error"] is True and res["write_after"]["runs"] == 1
            and "check in Outlook whether it happened" in res["write_after"]["text"],
            "write tool that began its change is never repeated", json.dumps(res["write_after"]))

    # Every write handler marks where its change begins, or a retry could send or move twice.
    src = SERVER.read_text(encoding="ascii")
    for fn in ("Invoke-CreateDraft", "Invoke-SendMail", "Invoke-ForEachId", "Invoke-CreateEvent",
               "Invoke-SendMeetingInvite", "Invoke-SaveAttachments"):
        body = src[src.index(f"function {fn}("):]
        body = body[:body.index("\n}\n")]
        t.check("Start-Write" in body, f"{fn} calls Start-Write before changing anything")

    # Get-ItemById: a text that is no Outlook id is refused with a hint, before Outlook is asked.
    res = run_library(shell, """
        @(foreach ($id in $data) { try { Get-ItemById $id; 'no error' } catch { $_.Exception.Message } })""",
                      ["subject line", "xyz|00AB", "|00CD", "00AB 00CD", "00AB-12345G"])
    t.check(len(res) == 5 and all(r.startswith("id not found: it is not an Outlook id.") and "list_mail" in r for r in res),
            "Get-ItemById refuses a non-id with a copy hint", json.dumps(res)[:400])

    # Get-Config: anything unexpected means read-only.
    with tempfile.TemporaryDirectory() as tmp:
        cases = []
        for i, (name, content, env_ro, _, _) in enumerate(CONFIG_CASES):
            d = Path(tmp) / str(i)
            d.mkdir()
            if content is not None:
                (d / "config.json").write_text(content, encoding="utf-8")
            cases.append({"file": win_path(d / "config.json"), "env": env_ro})
        res = run_library(shell, """
            foreach ($c in $data) {
                $ConfigFile = $c.file
                $env:OUTLOOK_MCP_READ_ONLY = if ($c.env) { '1' } else { '' }
                $r = Get-Config
                , [ordered]@{ read_only = $r.read_only; allow_send = $r.allow_send; problem = $r.problem; roots = @($r.attachment_roots); save = $r.save_root }
            }""", cases)
    for (name, content, _, want_ro, want_problem), r in zip(CONFIG_CASES, res):
        # Sending is on unless allow_send is false or the config is broken (then it is off too).
        want_send = not want_problem and '"allow_send": false' not in (content or "")
        t.check(r["read_only"] is want_ro and bool(r["problem"]) is want_problem and r["allow_send"] is want_send,
                f"config: {name}", json.dumps(r)[:300])
    valid = res[-1]
    t.check(valid["roots"] == ["C:\\Data\\Out"] and valid["save"] == "C:\\Data\\In", "config: roots applied",
            json.dumps(valid))

    # Dates for create_event / free_busy.
    res = run_library(shell, """
        foreach ($s in '2026-12-01T14:30', '2026-12-01 14:30', '2026-12-01') { (ConvertTo-LocalDate $s 'x').ToString('yyyy-MM-dd HH:mm') }
        try { ConvertTo-LocalDate '01.12.2026' 'x' } catch { 'refused' }""")
    t.check(res == ["2026-12-01 14:30", "2026-12-01 14:30", "2026-12-01 00:00", "refused"], "dates parse", str(res))

    # Merge-Intervals for free_busy.
    res = run_library(shell, """
        $d = [datetime]'2026-12-01'
        $m = Merge-Intervals @(@($d.AddHours(9), $d.AddHours(10)), @($d.AddHours(9.5), $d.AddHours(11)), @($d.AddHours(12), $d.AddHours(13)))
        , @($m | ForEach-Object { $_[0].ToString('HH:mm') + '-' + $_[1].ToString('HH:mm') })""")
    t.check(res == ["09:00-11:00", "12:00-13:00"], "free_busy interval merge", str(res))

    # Server source stays ASCII (Windows PowerShell reads it in the ANSI code page).
    for f in (SERVER, HOOK, ROOT / "skills" / "outlook-doctor" / "scripts" / "doctor.ps1"):
        t.check(f.read_bytes().isascii(), f"{f.name} is ASCII")


def hook_checks(t, shell):
    def run_hook(payload, **env):
        started = time.time()
        # Started exactly as hooks.json declares it (exec form through the launcher).
        out = subprocess.run(launch_command("hook", shell), input=payload, capture_output=True, text=True,
                             encoding="utf-8", errors="replace", env=ps_env(**env), timeout=60)
        try:
            decision = json.loads(out.stdout)["hookSpecificOutput"]
        except (ValueError, KeyError, TypeError):
            decision = {}
        return out, decision, time.time() - started

    for tool, tool_input in (("send_mail", {"confirm": True, "draft_id": "0000|0000"}),
                             ("send_meeting_invite", {"confirm": True, "event_id": "0000|0000"}),
                             ("move_mail", {"ids": ["0000|0000"], "folder": "inbox/\u00d6nemli"}),
                             ("delete_mail", {"ids": ["0000|0000"]})):
        payload = json.dumps({"tool_name": f"mcp__plugin_outlook-local_outlook__{tool}", "tool_input": tool_input})
        out, decision, _ = run_hook(payload)
        t.check(out.returncode == 0 and decision.get("permissionDecision") == "ask" and out.stdout.isascii(),
                f"hook asks for {tool}", out.stdout[-300:] + out.stderr[-300:])
    # A mis-copied id: the hook still asks, and says why it cannot show the details (no 11 s wait).
    payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__send_mail",
                          "tool_input": {"confirm": True, "draft_id": "00AB12-000000"}})
    out, decision, took = run_hook(payload)
    why = decision.get("permissionDecisionReason", "")
    t.check(decision.get("permissionDecision") == "ask" and ("copied wrong" in why or "Outlook is not running" in why)
            and took < 8, f"hook names a mis-copied id and still asks ({took:.1f} s)", why[-300:] + out.stderr[-300:])
    out, decision, _ = run_hook("not json")
    t.check(decision.get("permissionDecision") == "ask", "hook asks on garbage input", out.stdout[-200:])
    payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__send_mail",
                          "tool_input": {"confirm": True, "draft_id": "0000|0000"}})
    out, decision, took = run_hook(payload, OUTLOOK_MCP_HOOK_TEST_DELAY_MS="20000")
    t.check(decision.get("permissionDecision") == "ask" and "did not answer" in decision.get("permissionDecisionReason", "")
            and took < 20, f"hook answers ask within its time limit when Outlook hangs ({took:.1f} s)",
            out.stdout[-300:] + out.stderr[-300:])


def launcher_checks(t, shell):
    """The launcher finds the plugin wherever Claude Code installed it.

    A copy of the plugin goes to a folder with a quote and a space in its name. In WSL that folder is
    on the Linux file system (/tmp), the case a plugin installed inside WSL has.
    """
    with tempfile.TemporaryDirectory(dir="/tmp" if ON_WSL else None) as tmp:
        root = Path(tmp) / "plug in's"
        shutil.copytree(ROOT / "server", root / "server")
        shutil.copytree(ROOT / "hooks", root / "hooks")
        where = "Linux folder from WSL" if ON_WSL else "Windows folder"
        c = Client(shell, env=server_env(Path(tmp) / "settings"), root=root)
        try:
            init = c.initialize()["result"]
            t.check(init["serverInfo"]["name"] == "outlook-local", f"launcher starts the server from a {where}")
        finally:
            c.close()
        payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__delete_mail", "tool_input": {"ids": []}})
        out = subprocess.run(launch_command("hook", shell, root), input=payload, capture_output=True, text=True,
                             encoding="utf-8", errors="replace", timeout=60)
        t.check('"ask"' in out.stdout, f"launcher runs the hook from a {where}", out.stdout[-200:] + out.stderr[-300:])
    missing = "/nonexistent/outlook-local" if ON_WSL else "C:\\nonexistent\\outlook-local"
    out = subprocess.run(launch_command("mcp", shell, missing), input="", capture_output=True, text=True,
                         encoding="utf-8", errors="replace", timeout=60)
    t.check(out.returncode != 0 and not out.stdout.strip(), "launcher fails cleanly when the plugin folder is missing",
            out.stdout[-200:] + out.stderr[-200:])
    # The hook must fail closed: a hook that cannot start still answers "ask".
    payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__send_mail",
                          "tool_input": {"confirm": True, "draft_id": "0000|0000"}})
    started = time.time()
    out = subprocess.run(launch_command("hook", shell, missing), input=payload, capture_output=True, text=True,
                         encoding="utf-8", errors="replace", timeout=60)
    try:
        decision = json.loads(out.stdout)["hookSpecificOutput"]
    except (ValueError, KeyError, TypeError):
        decision = {}
    t.check(out.returncode == 0 and decision.get("permissionDecision") == "ask"
            and "could not start" in decision.get("permissionDecisionReason", ""),
            f"hook asks when its launcher cannot find the plugin ({time.time() - started:.1f} s)",
            out.stdout[-300:] + out.stderr[-300:])


def static_checks(t, manifest):
    hooks = json.loads((ROOT / "hooks" / "hooks.json").read_text(encoding="utf-8"))
    entry = hooks["hooks"]["PreToolUse"][0]
    for tool in sorted(READ_TOOLS | WRITE_TOOLS):
        for prefix in ("mcp__plugin_outlook-local_outlook__", "mcp__outlook__"):
            hit = re.fullmatch(entry["matcher"], prefix + tool) is not None
            t.check(hit is (tool in HOOKED), f"hook matcher {'covers' if tool in HOOKED else 'skips'} {prefix}{tool}")
    t.check(entry["hooks"][0]["timeout"] >= 20, "hook timeout leaves room for the 8 s lookup")
    # Exec form (command + args): no shell, so the launcher works the same under Git Bash, PowerShell and bash.
    mcp = json.loads((ROOT / ".mcp.json").read_text(encoding="utf-8"))["mcpServers"]["outlook"]
    for name, spec in (("server", mcp), ("hook", entry["hooks"][0])):
        t.check(spec.get("command") == "powershell.exe" and isinstance(spec.get("args"), list),
                f"{name} starts in exec form with Windows PowerShell")
        t.check(all(a.isascii() for a in spec.get("args", [])), f"{name} launcher is ASCII")
    gen = subprocess.run([sys.executable, str(ROOT.parent.parent / "tools" / "gen-launch.py"), "--check"],
                         capture_output=True, text=True)
    t.check(gen.returncode == 0, ".mcp.json and hooks.json match tools/gen-launch.py", gen.stdout + gen.stderr)
    t.check(manifest.get("engines", {}).get("claude-code", "").startswith(">="),
            "plugin.json states the minimum Claude Code version (hook exec form)")
    # The hook reads the same ids as the server: one Get-IdCheck, two copies (the hook runs on its own).
    def id_check_body(path):
        text = (ROOT / path).read_text(encoding="ascii")
        m = re.search(r"function Get-IdCheck\(\[string\]\$entry\) \{\n(.*?)\n\s*\}\n", text, re.S)
        return [line.strip() for line in m.group(1).splitlines()] if m else None
    server_body, hook_body = id_check_body("server/outlook-mcp.ps1"), id_check_body("hooks/confirm-send.ps1")
    t.check(server_body is not None and server_body == hook_body, "hook and server compute the same id check",
            json.dumps([server_body, hook_body])[:400])
    market = json.loads((ROOT.parent.parent / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    t.check(market["plugins"][0]["version"] == manifest["version"], "marketplace version matches plugin.json")
    mcpb = ROOT.parent.parent / "mcpb" / "manifest.json"
    if mcpb.exists():
        t.check(json.loads(mcpb.read_text(encoding="utf-8"))["version"] == manifest["version"],
                "mcpb version matches plugin.json")


def main():
    t = Checks()
    manifest = json.loads((ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    static_checks(t, manifest)
    for shell in shells():
        t.prefix = f"[{shell}] "
        protocol_checks(t, shell, manifest)
        unit_checks(t, shell)
        hook_checks(t, shell)
        launcher_checks(t, shell)
    return t.finish()


if __name__ == "__main__":
    sys.exit(main())
