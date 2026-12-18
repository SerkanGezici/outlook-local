#!/usr/bin/env python3
"""Live test against the desktop Outlook that is open on this PC, with each PowerShell found.

Never sends mail or invitations. Every draft and calendar item it creates (addressed to the account's
own address, reminders off, shown as free) is permanently deleted at the end, together with the files
it wrote below Downloads. Mark, move and delete are only tried on the test's own drafts. The server's
settings folder is redirected to a temporary folder, so the user's real kill switch and config stay
untouched. Needs classic Outlook running. Run: python tests/test_live.py   (Windows Python or WSL)
"""
import datetime
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from mcp_client import (Checks, Client, launch_command, local_path, pwsh, refused, run_library, server_env,  # noqa: E402
                        shells, win_path, windows_folder)

TURKISH = "Türkçe ÇĞİÖŞÜ çğıöşü test"
REPLY_PREFIXES = ("RE:", "YNT:", "AW:")


def cleanup(t, created):
    """Permanently delete the test's own items by id: move to Deleted Items first, then delete there."""
    if not created:
        return
    ids = ";".join(created)
    ps = ("$ns=(New-Object -ComObject Outlook.Application).GetNamespace('MAPI');$n=0;"
          f"foreach($id in '{ids}'.Split(';')){{$i=$ns.GetItemFromID(($id -split '[-|]')[0]);"
          "$d=$i.Parent.Store.GetDefaultFolder(3);"
          "if($i.Parent.EntryID -ne $d.EntryID){$i=$i.Move($d)};$i.Delete();$n++};\"deleted $n\"")
    out = pwsh(ps)
    t.check(out.stdout.strip() == f"deleted {len(created)}", "test items cleaned up",
            out.stdout[-200:] + out.stderr[-300:])


def read_checks(t, c, shell):
    """Read-only checks: ids from list_mail always open, and an empty unread list says where unread mail is."""
    # read_mail with valid ids: 10 in a row, then 10 written at once (a client's parallel calls). The server
    # loop is single-threaded; a failure here would be a real COM problem, not a wrong id.
    ten, err = c.call("list_mail", folder="inbox", limit=10)
    ids = [m["id"] for m in (ten or {}).get("mails", [])]
    if ids:
        errors = [e for e in (c.call("read_mail", id=i, max_chars=100)[1] for i in ids) if e]
        t.check(not errors, f"read_mail {len(ids)} times in a row", "; ".join(errors)[:300])
        errors = [e for _, e in c.call_many([("read_mail", {"id": i, "max_chars": 100}) for i in ids]) if e]
        t.check(not errors, f"read_mail {len(ids)} calls sent at once", "; ".join(errors)[:300])
        entry, check = ids[0].split("-")
        flip = entry[:40] + ("0" if entry[40] != "0" else "1") + entry[41:]
        for bad in (entry[:-8] + "-" + check, flip + "-" + check, entry + "-" + check[:-1], "00000000-" + check):
            _, err = c.call("read_mail", id=bad)
            t.check(refused(err, "id not found") and "list_mail" in err, "read_mail with a mis-copied id -> copy hint",
                    err or "no error")
        _, err = c.call("read_mail", id=flip + "-" + check)
        t.check("copied wrong" in (err or ""), "a mis-copied EntryID is named as copied wrong", err or "no error")
        # Ids from before 1.4.0 ("<EntryID>|<StoreID>") still open, also with the StoreID mis-copied the way a model
        # did it (a few characters of the data file's path dropped or added).
        store = run_library(shell, "[string](Get-Namespace).GetItemFromID($data.e).Parent.StoreID", {"e": entry})
        for name, old in (("exact", f"{entry}|{store}"), ("dropped", f"{entry}|{store[:200]}{store[204:]}"),
                          ("added", f"{entry}|{store[:200]}0061{store[200:]}"),
                          ("letters", f"{entry}|{store[:200]}J{store[200:300]}m{store[300:]}")):
            _, err = c.call("read_mail", id=old, max_chars=100)
            t.check(err is None, f"read_mail with an id from before 1.4.0 ({name} StoreID)", err or "")
        _, err = c.call("read_mail", id=f" {ids[0]} ")
        t.check(err is None, "read_mail trims spaces around the id", err or "")

    # unread_only with no result names the folders that do have unread mail (never a silent 0).
    none, err = c.call("list_mail", folder="sent", unread_only=True, limit=5)
    if none and none["count"] == 0:
        want = run_library(shell, "Format-UnreadHint ([int](Resolve-Folder 'sent').UnReadItemCount) $false "
                                  "(Get-UnreadFolders (Resolve-Folder 'sent'))")
        others = run_library(shell, "Get-UnreadFolders (Resolve-Folder 'sent')")
        outbox_name = run_library(shell, "(Get-Namespace).GetDefaultFolder(4).Name")
        t.check(none.get("hint") == want and all(x["unread"] > 0 for x in others)
                and not any(x["folder"].endswith("/" + outbox_name) for x in others),
                f"list_mail unread_only 0 -> hint ({len(others)} folders with unread)",
                json.dumps(none.get("hint"))[:300])
    else:
        t.skip("list_mail unread hint", err or "Sent Items has unread mail")
    unread, err = c.call("list_mail", folder="inbox", unread_only=True, limit=50)
    hits, err2 = c.call("search_mail", query="read:no", folder="inbox", limit=50)
    t.check(err is None and err2 is None and (unread["count"] > 0) == (hits["count"] > 0),
            f"inbox unread: list_mail {unread and unread['count']} and search_mail read:no {hits and hits['count']} agree",
            (err or err2 or "")[:300])


def run(t, shell):
    tag = f"mcp-test-{os.getpid()}-{shell.split('.')[0]}"
    profile_win = windows_folder("UserProfile")
    documents_win = windows_folder("MyDocuments")
    downloads = local_path(profile_win + r"\Downloads")
    fixture_dir = downloads / tag
    save_dir = downloads / "outlook-mcp" / tag
    junction_win = profile_win + rf"\Downloads\{tag}-junction"  # never derived from an existing junction

    settings = Path(tempfile.mkdtemp(prefix="outlook-mcp-test-"))
    c = Client(shell, env=server_env(settings))
    created = []
    try:
        c.initialize()

        folders, err = c.call("list_folders", depth=1)
        t.check(err is None and len(folders) > 0, "list_folders", err or "")
        accounts, err = c.call("list_accounts")
        t.check(err is None and len(accounts) > 0 and accounts[0]["email"], "list_accounts", err or "")

        inbox, err = c.call("list_mail", folder="inbox", limit=4)
        t.check(err is None and inbox["count"] > 0, "list_mail inbox", err or "")
        first = inbox["mails"][0] if inbox and inbox["count"] else None
        if inbox and inbox["count"] == 4:
            p1, _ = c.call("list_mail", folder="inbox", limit=2)
            p2, err = c.call("list_mail", folder="inbox", limit=2, offset=p1["next_offset"])
            t.check(err is None and [m["id"] for m in p1["mails"] + p2["mails"]] == [m["id"] for m in inbox["mails"]],
                    "list_mail paging with next_offset", err or json.dumps(p2)[:300])
        if first:
            mail, err = c.call("read_mail", id=first["id"], max_chars=300)
            t.check(err is None and mail["subject"] == first["subject"], "read_mail", err or "")
            t.check(mail and "reply_to" in mail and "reply_to_warning" in mail, "read_mail has reply_to fields")
            t.check(all("conversation_id" in m and "conversation_topic" in m for m in inbox["mails"])
                    and isinstance(first["conversation_topic"], str),
                    "list_mail returns conversation_id and conversation_topic", json.dumps(first)[:300])
            topics = [m["conversation_id"] or m["conversation_topic"] for m in inbox["mails"]]
            t.check(("thread_hint" in inbox) == (len(set(topics)) < len(topics)),
                    "list_mail thread_hint only when a thread repeats", json.dumps(inbox.get("thread_hint"))[:300])
            thread, err = c.call("get_thread", id=first["id"])
            t.check(err is None and thread["count"] >= 1 and thread["method"] in ("conversation", "topic"),
                    f"get_thread ({thread and thread['method']}, {thread and thread['count']} mails)", err or "")

            word = next((w for w in (first["subject"] or "").split() if len(w) >= 4), None)
            if word:
                t0 = time.time()
                hits, err = c.call("search_mail", query=word, limit=5, since_days=60)
                took = time.time() - t0
                t.check(err is None and any(m["id"] == first["id"] for m in hits["mails"]),
                        f"search_mail '{word}' finds newest mail", err or json.dumps(hits)[:300])
                # Body must go through the search index; a full scan takes minutes on a large inbox.
                t.check(took < 30, f"search_mail under 30 s ({took:.1f} s)")
                # Outlook search syntax: operators narrow instead of being matched as literal text.
                sender = (first.get("from_email") or "").split("@")[0]
                q = f'subject:"{word}" AND from:{sender}' if sender else f'subject:"{word}"'
                hits, err = c.call("search_mail", query=q, limit=5, since_days=60)
                t.check(err is None and any(m["id"] == first["id"] for m in hits["mails"]),
                        f"search_mail Outlook syntax '{q}'", err or json.dumps(hits)[:300])
                hits, err = c.call("search_mail", query=word, limit=5, since_days=60)
                t.check(err is None and hits["searched_folders"] > 1 and "folders_note" in hits,
                        f"search_mail without folder searches all mail folders ({hits and hits['searched_folders']})",
                        err or json.dumps(hits)[:300])
                hits, err = c.call("search_mail", query="read:no", limit=50, since_days=60)
                t.check(err is None and all(m["unread"] for m in hits["mails"]),
                        "search_mail read:no returns only unread", err or json.dumps(hits)[:300])
                hits, err = c.call("search_mail", query="zz-no-such-" + tag, since_days=60)
                t.check(err is None and hits["count"] == 0 and hits.get("hint"), "search_mail no match -> hint",
                        err or json.dumps(hits)[:300])

        read_checks(t, c, shell)

        sent, err = c.call("list_mail", folder="sent", limit=30)
        me = sent["mails"][0]["from_email"] if sent and sent["count"] else None
        t.check(bool(me), "own address from Sent Items", err or "")
        # QAP-91: a mail the user sent is found without naming the Sent folder.
        sent_word = next((w for w in ((sent or {}).get("mails") or [{}])[0].get("subject", "").split() if len(w) >= 5), None)
        if sent_word:
            hits, err = c.call("search_mail", query=f'subject:"{sent_word}"', limit=10, since_days=60)
            t.check(err is None and any(m["id"] == sent["mails"][0]["id"] for m in hits["mails"]),
                    f"search_mail finds a sent mail without a folder ('{sent_word}')", err or json.dumps(hits)[:300])

        # strip_quoted on a sent reply: those carry the quoted thread below a reply header.
        replies = [m for m in (sent or {}).get("mails", []) if (m["subject"] or "").upper().startswith(REPLY_PREFIXES)]
        # A subject that starts with RE: is not always a reply: a new mail can be given such a subject and carry no
        # quoted thread. Take the newest one whose body has a reply header; if it is not stripped, that is a failure.
        header_rx = re.compile(r"^\s*(From|Kimden|G\u00f6nderen|Von|Sent|-+ ?Original Message ?-+)\s*:?|wrote:\s*$|yazd\u0131:\s*$",
                               re.I | re.M)
        quoted = None
        for m in replies[:10]:
            full, _ = c.call("read_mail", id=m["id"], max_chars=500000)
            if full and header_rx.search(full["body"] or ""):
                quoted = (m, full)
                break
        if quoted:
            m, full = quoted
            short, err = c.call("read_mail", id=m["id"], max_chars=500000, strip_quoted=True)
            ok = (err is None and full and short and short["quoted_chars_removed"] > 0
                  and len(short["body"]) < len(full["body"]) and short["body"].strip())
            t.check(ok, f"read_mail strip_quoted ({full and len(full['body'])} -> {short and len(short['body'])} chars)",
                    err or (short and short["body"][-300:]) or "")
        elif replies:
            t.skip("read_mail strip_quoted", f"none of the last {min(len(replies), 10)} RE: mails has a reply header")
        if replies:
            thread, err = c.call("get_thread", id=replies[0]["id"])
            t.check(err is None and thread["count"] >= 1, f"get_thread on a reply ({thread and thread['count']} mails)",
                    err or "")
        else:
            t.skip("read_mail strip_quoted", "no reply among the last 30 sent items")

        if me:
            found, err = c.call("search_contacts", query=me)
            t.check(found and found["resolved"] and (found["resolved"]["email"] or "").lower() == me.lower(),
                    "search_contacts resolves own address", err or json.dumps(found)[:300])
        nothing, err = c.call("search_contacts", query="zz-no-such-person-" + tag)
        t.check(err is None and nothing["count"] == 0 and not nothing["resolved"] and nothing["note"],
                "search_contacts no match -> note", err or json.dumps(nothing)[:300])

        # The Outbox is never read: touching a queued mail there makes Outlook stop sending it.
        _, err = c.call("list_mail", folder="outbox")
        t.check(refused(err, "Outbox is not read"), "list_mail on Outbox refused", err or "")
        store = (folders or [{}])[0].get("path", "").split("/")[0]
        if store:
            hits, err = c.call("search_mail", query="a", folder=store, include_subfolders=True, fields="subject",
                               since_days=1, limit=1)
            outbox_name = run_library(shell, "(Get-Namespace).GetDefaultFolder(4).Name")
            t.check(err is None and not any(s["folder"].endswith("/" + outbox_name) for s in hits["skipped_folders"])
                    and not any(m["folder"].endswith("/" + outbox_name) for m in hits["mails"])
                    and hits["searched_folders"] > 1, "search_mail over a whole store skips the Outbox", err or "")
        _, err = c.call("list_mail", folder="calendar")
        t.check(refused(err, "not a mail folder"), "list_mail on calendar refused", err or "")
        _, err = c.call("list_mail", folder="inbox/__no_such_folder__")
        t.check(refused(err, "Folder not found"), "unknown folder -> isError")

        # --- calendar ---
        cals, err = c.call("list_calendars")
        default_cal = next((x["path"] for x in (cals or {}).get("calendars", []) if x["is_default"]), None)
        t.check(err is None and default_cal, "list_calendars has the default calendar", err or json.dumps(cals)[:300])
        cal, err = c.call("list_calendar", days_ahead=14)
        t.check(err is None and "events" in cal and default_cal in cal.get("calendars", []),
                "list_calendar reads all calendars", err or json.dumps(cal)[:300])
        if default_cal:
            cal2, err = c.call("list_calendar", days_ahead=14, calendar=default_cal)
            keys = {(e["subject"], e["start"]) for e in (cal or {}).get("events", [])}
            t.check(err is None and cal2["calendar"] == default_cal and cal2["count"] <= cal["count"]
                    and all((e["subject"], e["start"]) in keys for e in cal2["events"]),
                    "list_calendar by path is part of all calendars", err or json.dumps(cal2)[:300])
        t.check(len(json.dumps(cal or {})) < 40000, f"list_calendar answer stays short ({len(json.dumps(cal or {}))} chars)")
        fb, err = c.call("free_busy", days=3)
        t.check(err is None and fb["people"][0]["who"] == "me" and "common_free" in fb, "free_busy own calendar",
                err or "")
        if me:
            fb, err = c.call("free_busy", attendees=[me], days=1)
            t.check(err is None and len(fb["people"]) == 2, "free_busy with an attendee (busy list or a clear error)",
                    err or json.dumps(fb)[:300])

        day = (datetime.date.today() + datetime.timedelta(days=3)).isoformat()
        appt, err = c.call("create_event", subject=f"[MCP TEST] {TURKISH}", start=f"{day}T06:00", duration_minutes=15,
                           show_as="free", reminder_minutes=-1, body="test")
        t.check(err is None and appt["status"] == "appointment saved" and appt["start"] == f"{day} 06:00",
                "create_event appointment", err or json.dumps(appt)[:300])
        if appt:
            created.append(appt["id"])
            listed, _ = c.call("list_calendar", days_ahead=4)
            t.check(any(e["subject"] == f"[MCP TEST] {TURKISH}" for e in (listed or {}).get("events", [])),
                    "created event appears in list_calendar")
            q, err = c.call("list_calendar", date_from=day, date_to=day, query=TURKISH[:4])
            t.check(err is None and [e["subject"] for e in q["events"]] == [f"[MCP TEST] {TURKISH}"],
                    "list_calendar date_from/date_to + query", err or json.dumps(q)[:300])
            ev, err = c.call("read_event", id=appt["id"])
            t.check(err is None and ev["subject"] == f"[MCP TEST] {TURKISH}" and ev["body"].strip() == "test"
                    and ev["is_meeting"] is False, "read_event on an appointment", err or json.dumps(ev)[:300])
            _, err = c.call("send_meeting_invite", confirm=True, event_id=appt["id"])
            t.check(refused(err, "not an unsent meeting"), "send_meeting_invite refuses a plain appointment", err or "")
        if me:
            meeting, err = c.call("create_event", subject="[MCP TEST] meeting", start=f"{day}T06:30", duration_minutes=15,
                                  show_as="free", reminder_minutes=-1, attendees=[me])
            t.check(err is None and "NOT sent" in meeting["status"] and meeting["attendees"],
                    "create_event with attendees saves an unsent meeting", err or json.dumps(meeting)[:300])
            if meeting:
                created.append(meeting["id"])
                ev, err = c.call("read_event", id=meeting["id"])
                att = (ev or {}).get("attendees", [])
                t.check(err is None and ev["is_meeting"] and ev["is_organizer"] and isinstance(ev["responses"], dict)
                        and any((a["email"] or "").lower() == me.lower() for a in att)
                        and all(a["response"] in ("organizer", "accepted", "tentative", "declined", "not_responded") for a in att),
                        "read_event lists attendees with their answers", err or json.dumps(ev)[:400])
                # Never confirm=True on a real meeting here: that would send invitations.
                _, err = c.call("send_meeting_invite", event_id=meeting["id"])
                t.check(refused(err, "confirm must be true"), "send_meeting_invite needs confirm", err or "")
                # The guard that keeps already-sent meetings out must still let a new one through.
                never = run_library(shell, "Test-MeetingNeverSent (Get-ItemById $data.id)", {"id": meeting["id"]})
                t.check(never is True, "a new unsent meeting reads as never sent (PidLidFInvited)", str(never))
                # The send hook opens a meeting by its event_id and names it (it never sends).
                payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__send_meeting_invite",
                                      "tool_input": {"event_id": meeting["id"], "confirm": True}})
                out = subprocess.run(launch_command("hook", shell), input=payload, capture_output=True, text=True,
                                     timeout=60)
                try:
                    why = json.loads(out.stdout)["hookSpecificOutput"]["permissionDecisionReason"]
                except (ValueError, KeyError):
                    why = out.stdout[-300:] + out.stderr[-300:]
                t.check("[MCP TEST] meeting" in why and "details unavailable" not in why,
                        "hook opens a meeting by event_id", why[-300:])
        _, err = c.call("create_event", subject="x", start="tomorrow 3pm")
        t.check(refused(err, "yyyy-MM-ddTHH:mm"), "create_event refuses an unclear date", err or "")

        # --- attachment path sandbox (all refused before Outlook or the filesystem is touched) ---
        fixture_dir.mkdir(parents=True, exist_ok=True)
        fixture = fixture_dir / "ek-örnek.txt"
        fixture.write_text(f"ek içeriği {TURKISH}\n", encoding="utf-8")
        bad_paths = {
            "/home/user/.ssh/id_rsa": "absolute",
            r"\\127.0.0.1\c$\Windows\win.ini": "network and device",
            "//127.0.0.1/c$/x.txt": "network and device",
            r"C:\Windows\win.ini": "only files below",
            documents_win + r"\..\.ssh\id_rsa": "only files below",
            "ek.txt": "absolute",
        }
        for p, needle in bad_paths.items():
            _, err = c.call("create_draft", to=me, subject="[MCP TEST] must fail", attachments=[p])
            t.check(refused(err, needle), f"attachment refused: {p}", err or "draft was created")
        mk = pwsh(f"New-Item -ItemType Junction -Path '{junction_win}' -Target 'C:\\Windows' | Out-Null; 'ok'")
        if mk.stdout.strip() == "ok":
            _, err = c.call("create_draft", to=me, subject="[MCP TEST] must fail", attachments=[junction_win + r"\win.ini"])
            t.check(refused(err, "links and junctions"), "attachment through a junction refused", err or "")
        else:
            t.skip("junction test", mk.stderr[-200:])
        _, err = c.call("create_draft", to=me, subject="[MCP TEST] must fail", from_account="nobody@example.invalid")
        t.check(refused(err, "not found"), "create_draft unknown from_account refused", err or "")

        # --- new draft with Turkish text, an allowed attachment and an explicit account ---
        account = accounts[0]["email"] if accounts else None
        draft, err = c.call("create_draft", to=me, subject=f"[MCP TEST] {TURKISH}", from_account=account,
                            body=f"Test draft, will not be sent.\n{TURKISH}", attachments=[win_path(fixture)])
        t.check(err is None and draft and draft["id"], "create_draft with attachment", err or "")
        if draft:
            draft_id = draft["id"]
            created.append(draft_id)
            t.check((draft["from"] or "").lower() == (account or "").lower(), "create_draft from_account",
                    f"{draft['from']} != {account}")
            t.check("ek-örnek.txt" in draft["attachments"], "draft attachment name", str(draft["attachments"]))
            # An inspector left open by the signature step makes Outlook refuse Send() (E_INVALIDARG).
            open_windows = run_library(shell, "@(foreach ($i in (Get-Outlook).Inspectors) { if ((Get-ItemId $i.CurrentItem) -eq $data.id) { 1 } }).Count",
                                       {"id": draft_id})
            t.check(open_windows == 0, "create_draft leaves no inspector open (else Send fails)", str(open_windows))
            back, err = c.call("read_mail", id=draft_id)
            ek_index = next((x["index"] for x in (back or {}).get("attachments", []) if x["name"] == "ek-örnek.txt"), 1)
            t.check(err is None and back["subject"] == f"[MCP TEST] {TURKISH}", "draft subject Turkish round-trip",
                    err or repr(back and back["subject"]))
            t.check(err is None and TURKISH in back["body"], "draft body Turkish round-trip")

            _, err = c.call("save_attachments", id=draft_id, indexes=[])
            t.check(refused(err, "indexes is empty"), "save_attachments indexes=[] refused", err or "")
            _, err = c.call("save_attachments", id=draft_id, indexes=[0])
            t.check(refused(err, "No attachment with index 0"), "save_attachments indexes=[0] refused", err or "")
            saved, err = c.call("save_attachments", id=draft_id, indexes=[ek_index], subfolder=tag)
            ok = err is None and saved["count"] == 1 and local_path(saved["files"][0]["windows_path"]).read_text(
                encoding="utf-8").startswith("ek içeriği")
            t.check(ok, "save_attachments saves below Downloads\\outlook-mcp", err or json.dumps(saved))
            saved, err = c.call("save_attachments", id=draft_id, subfolder=r"..\..\..\Desktop")
            root = (profile_win + r"\Downloads\outlook-mcp" + "\\").lower()
            t.check(err is None and saved["directory"].lower().startswith(root),
                    "save_attachments subfolder cannot escape", err or json.dumps(saved))
            # Only the known sanitized name is removed, never a path the server returned.
            shutil.rmtree(downloads / "outlook-mcp" / ".._.._.._Desktop", ignore_errors=True)

            # --- organise: only the test's own draft ---
            r, err = c.call("mark_mail", ids=[draft_id], read=False, flag="follow_up", categories_add=["MCP-TEST"])
            res = (r or {}).get("results", [{}])[0]
            t.check(err is None and r["ok"] == 1 and res["unread"] and res["flagged"] and "MCP-TEST" in (res["categories"] or ""),
                    "mark_mail unread + flag + category", err or json.dumps(r)[:300])
            r, err = c.call("mark_mail", ids=[draft_id], read=True, flag="clear", categories_remove=["MCP-TEST"])
            res = (r or {}).get("results", [{}])[0]
            t.check(err is None and not res["unread"] and not res["flagged"] and "MCP-TEST" not in (res["categories"] or ""),
                    "mark_mail undo", err or json.dumps(r)[:300])
            _, err = c.call("move_mail", ids=[draft_id], folder="deleted")
            t.check(refused(err, "use delete_mail") or (err is None), "move_mail to Deleted Items routed to delete_mail",
                    err or "")
            for blocked in ("outbox", "drafts"):
                _, err = c.call("move_mail", ids=[draft_id], folder=blocked)
                t.check(refused(err, "Outbox or Drafts"), f"move_mail to {blocked} refused", err or "")
            r, err = c.call("move_mail", ids=[draft_id], folder="inbox")
            res = (r or {}).get("results", [{}])[0]
            t.check(err is None and r["ok"] == 1 and res["new_id"], "move_mail to inbox", err or json.dumps(r)[:300])
            if res.get("new_id"):
                created[created.index(draft_id)] = draft_id = res["new_id"]
            r, err = c.call("delete_mail", ids=[draft_id])
            res = (r or {}).get("results", [{}])[0]
            t.check(err is None and r["ok"] == 1 and "Deleted Items" in res.get("note", ""), "delete_mail moves to Deleted Items",
                    err or json.dumps(r)[:300])
            if res.get("new_id"):
                created[created.index(draft_id)] = draft_id = res["new_id"]
                r, err = c.call("delete_mail", ids=[draft_id])
                res = (r or {}).get("results", [{}])[0]
                t.check(r and r["failed"] == 1 and "permanent" in res.get("error", ""),
                        "delete_mail refuses a permanent delete", err or json.dumps(r)[:300])

        # --- allow_send=false: drafts still work, sending is refused ---
        c2 = Client(shell, env=server_env(settings, OUTLOOK_MCP_ALLOW_SEND="false"))
        try:
            c2.initialize()
            d2, err = c2.call("create_draft", to=me, subject="[MCP TEST] allow_send off", body="x", include_signature=False)
            t.check(err is None and "switched off" in d2["status"], "allow_send=false: draft saved, user told to send from Outlook",
                    err or json.dumps(d2)[:300])
            if d2:
                created.append(d2["id"])
                _, err = c2.call("send_mail", confirm=True, draft_id=d2["id"])
                t.check(refused(err, "Sending is switched off"), "allow_send=false: send_mail refused", err or "")
        finally:
            c2.close()

        # --- the send hook names every recipient by its real address (never sends) ---
        hd, err = c.call("create_draft", to=me, subject="[MCP TEST] hook\nTo: fake@example.invalid",
                         body="hook preview", include_signature=False)
        t.check(err is None and hd, "hook test draft", err or "")
        if hd:
            created.append(hd["id"])
            eid = hd["id"].split("-")[0]
            pwsh("$ns=(New-Object -ComObject Outlook.Application).GetNamespace('MAPI');"
                 f"$m=$ns.GetItemFromID('{eid}');"
                 "$r=$m.Recipients.Add('boss@example.invalid <other@example.invalid>');$r.Type=2;[void]$r.Resolve();$m.Save()",
                 shell)
            payload = json.dumps({"tool_name": "mcp__plugin_outlook-local_outlook__send_mail",
                                  "tool_input": {"draft_id": hd["id"], "confirm": True}})
            out = subprocess.run(launch_command("hook", shell), input=payload, capture_output=True, text=True, timeout=60)
            try:
                why = json.loads(out.stdout)["hookSpecificOutput"]["permissionDecisionReason"]
            except (ValueError, KeyError):
                why = out.stdout[-300:] + out.stderr[-300:]
            t.check(f"<{me.lower()}>" in why.lower() or f"To (1): {me}".lower() in why.lower(), "hook shows To by address", why)
            t.check("CC (1): boss@example.invalid" in why, "hook counts recipients by type", why)
            t.check('Subject: "[MCP TEST] hook To: fake@example.invalid"' in why, "hook keeps the subject on one quoted line", why)
            t.check("boss@example.invalid" in why and ("NOT RESOLVED" in why or "DIFFERS" in why), "hook marks a spoofed name", why)
            t.check('Body: "hook preview' in why, "hook shows a body preview", why)

        # --- HTML, reply and forward drafts ---
        html, err = c.call("create_draft", to=me, subject="[MCP TEST] html", html=True,
                           body="<p><b>kalın</b> metin</p>", include_signature=False)
        t.check(err is None and "kalın" in html["body_preview"], "create_draft html", err or "")
        if html:
            created.append(html["id"])
        if first:
            reply, err = c.call("create_draft", reply_to_id=first["id"], mode="reply", body="[MCP TEST] reply")
            t.check(err is None and reply["to"] and first["subject"] in reply["subject"],
                    "create_draft reply keeps subject and fills To", err or json.dumps(reply)[:300])
            if reply:
                created.append(reply["id"])

        # --- send gate with real ids: nothing below may send ---
        if first:
            _, err = c.call("send_mail", confirm=True, draft_id=first["id"])
            t.check(refused(err, "already sent"), "send_mail refuses a received mail as draft_id", err or "")
        if appt:
            _, err = c.call("send_mail", confirm=True, draft_id=appt["id"])
            t.check(refused(err, "not a mail item"), "send_mail refuses a calendar item", err or "")
    finally:
        c.close()
        cleanup(t, created)
        out = pwsh(f"$j=Get-Item -LiteralPath '{junction_win}' -Force -ErrorAction SilentlyContinue;"
                   "if ($j -and $j.LinkType -eq 'Junction') { [IO.Directory]::Delete($j.FullName, $false) };"
                   f"Test-Path -LiteralPath '{junction_win}'")
        t.check(out.stdout.strip() == "False", "test junction removed", out.stdout + out.stderr[-200:])
        shutil.rmtree(fixture_dir, ignore_errors=True)
        shutil.rmtree(save_dir, ignore_errors=True)
        shutil.rmtree(settings, ignore_errors=True)


def main():
    t = Checks()
    if "True" not in pwsh("[bool](Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)").stdout:
        t.skip("whole test", "classic Outlook is not running; this test never starts it")
        return 0
    for shell in shells():
        t.prefix = f"[{shell}] "
        run(t, shell)
    return t.finish()


if __name__ == "__main__":
    sys.exit(main())
