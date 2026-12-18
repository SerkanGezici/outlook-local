# Active plan: outlook-local

Status: 🔴 P0 blocking · 🟠 P1 · 🟡 P2 · 🟢 P3 · ✅ done · 💬 open question

## Release

| ID | Status | Item | Effort |
|---|---|---|---|
| REL-2 | 🟡 | Try `/brief`, `/triage`, `/reply` in a real session (hook prompt already verified, see V1-5) | S |
| REL-3 | 🟡 | Install `.mcpb` 1.1.0 in Claude Desktop once (1.0.0 installed) | S |
| REL-4 | 🟡 | Smoke-test on a second Windows PC (no PowerShell 7, ideally Exchange/Microsoft 365 account) | S |
| REL-5 | 💬 | **Note v1.3.0:** the WSL launcher is back in `.mcp.json`/`hooks.json` (inline `-Command`), so the directory validator's "exec -File only" rule fails again; when Verified, decide between WSL support and a directory-only build. Anthropic directory (portal re-validation on main @ b74601a: 6 blocking, 8 refused, 2 warnings, down from 12/9/3). All that is left comes from two rules: non-Verified orgs may not ship local MCP servers, command hooks, `.ps1` files or `allowed-tools` beyond Read/Grep/Glob/LS; and the validator does not read PowerShell scripts, so registry, credential and "hook can approve" findings stay for a human reviewer. Owner: request "Verified" (claude.ai/directory/manage > Help and appeals > Request verified; paid plan + proven domain), then re-validate `plugins/outlook-local` and submit with an appeal note for the PowerShell findings | S |
| REL-6 | 🟡 | Announce: r/ClaudeAI, Claude Discord, community marketplace lists (with a short demo GIF) | S |

## Open questions / not verified

| ID | Status | Item |
|---|---|---|
| Q-2 | 🟡 | Flaky on Windows Python (also on v1.2.1, 1 of 2 runs): `list_changed after read-only off` gets two notifications, or the test's `config.json` write fails with PermissionError while the server reads it. WSL runs pass |
| Q-1 | 💬 | Exchange-only paths not tested live (this PC has IMAP accounts): `search_contacts` EX-address resolution, `list_calendar owner=` shared calendars, `free_busy` for colleagues, `get_thread` via conversation index (falls back to topic on IMAP) |

## Ideas (not planned yet)

| ID | Status | Item | Note |
|---|---|---|---|
| F-9 | 🟢 | `respond_to_meeting` (accept / tentative / decline an invitation) | sends to the organiser: same draft-confirm model and hook |
| F-10 | 🟢 | Tasks / To Do (flagged mail as tasks, task list) | |

## Not planned

- New Outlook (`olk.exe`) and Outlook for Mac: no COM API; that is Microsoft Graph, i.e. the official Microsoft 365 connector.
- Permanent deletion, bulk sending, auto-send rules.

## Archive

| ID | Item | Evidence |
|---|---|---|
| R-15 | 1.5.1 (2026-12-19): with the index on, subject/sender/recipient terms go through the index too (ci_startswith/phrasematch; 11 folders 9.4 s -> 1.1 s); because the index lags behind new mail, the last 30 days are always also searched exactly (LIKE); date conditions are applied first and the rest on what they leave (30-day header search 5.3 s -> 0.17 s on a 64k inbox) | test_protocol 412/412, test_live 192 pass; search 'OpenAI' over 11 folders 18.5 s -> 7.8 s |
| R-14 | 1.5.0 (2026-12-18, Quadro AI Pilot QAP-90/91/92): (1) tool results are compact JSON with the text kept as text (indented JSON with every non-ASCII letter as \\uXXXX made a 20-mail search 30-49k chars; now ~13k) and capped at 30k chars with `cut_for_size`; search limit max 50; Exchange sender lookups cached and summaries built for the final list only (20 summaries x 0.7 s were the slow part). (2) `search_mail` without `folder` searches every mail folder of every account (Sent Items included; Deleted, Junk, Outbox, sync issues, RSS left out), an account name as folder means that account's folders; Gmail duplicates listed once; without the index the body is read newest-first across all folders in date windows; `to:`/`cc:` with an address are matched in each mail's recipients (meeting requests have no display-to text), Sent Items first. (3) `list_calendar` reads all calendars, `date_from`/`date_to`, `query`; meetings carry attendees with answers, `my_response`, `responses` (organizer only); new `read_event` (all attendees, recurrence, description, attachments; also from a meeting request mail) | test_protocol 412/412, test_live 192 pass (PS 5.1 + 7, index off); Gemini 3.8 Live end to end via the bridge |
| R-13 | (Q-3) 1.4.1 (2026-12-18): with the Windows Search index off (`IsInstantSearchEnabled=False`, e.g. after a failed catalog recovery) `search_mail` skipped the folder and returned 0. Now headers are searched with LIKE (~5 s on 64k mails) and the body of the newest mails is read one by one within 20 s (~0.1 s a mail; an unbounded body LIKE took 216 s and blocks Outlook); the result has `body_search` and a `note` saying how far the body was searched | A store that claims the index but cannot answer falls back the same way. New `date_from`/`date_to` (no index needed, ~0.1 s); `query` may be empty with a range. test_live strip_quoted now picks a sent mail with a reply header. Evidence: test_protocol 406/406, test_live all pass on PS 5.1 and 7 with the index off |
| R-12 | Ids are `<EntryID>-<6 check characters>` (first 3 bytes of SHA-256 of the EntryID); the StoreID is no longer part of an id. Root cause of R-9, R-10 and the Quadro AI Pilot "The information store could not be opened" reports: a model copying the old ~600-character `<EntryID>|<StoreID>` id by hand dropped or added a few characters inside the StoreID (the data file path in UTF-16 hex). Evidence from 173 local Claude Code session logs: Claude 24 of 24 ids exact; the Gemini bridge 24 of 84 ids mis-copied (17 read_mail, 6 send_mail draft_id, 1 move_mail), always inside the StoreID, never in the EntryID, and every one of them failed (read error, or the send hook showing "details unavailable"); every exact id opened. A mis-copied StoreID alone reproduces the error; the EntryID alone opens items of both mailboxes and calendar items. Also found: Outlook's Store object has no GetItemFromID, so the R-9/R-10 "ask through the store" fallback never ran; it now asks the namespace with each open mailbox's StoreID. The hook waits only while the mailbox answers with a store error. Old ids still work (StoreID ignored) | v1.4.0 |
| R-9 | (Root cause found in R-12: a mis-copied StoreID, not a busy mailbox; the store fallback never ran.) A mail of an open mailbox that Outlook cannot open for a moment ("The information store could not be opened" after the reconnect) is opened through its store, then asked again after 1.5 s and 3 s; if it still fails the error says the id is valid and to retry, instead of "id not found" (a model took it for a wrong id and searched unrelated files). An id whose store is not open still reads as wrong or cut, without waiting | v1.3.8 |
| R-10 | (Root cause found in R-12: the 3 failed tries had mis-copied draft_ids; "store lookup by id never matches" was that.) The send hook opens a just-saved draft patiently: right after create_draft from the bridge's server the IMAP mailbox answered "The information store could not be opened" for 7 s and more (store lookup by id never matches here), so the confirmation read "details unavailable" without recipients (Quadro AI Pilot, 3 of 4 live tries). Now it asks through the open store when it matches and again every 1.5 s, up to 8 tries (lookup limit 8 → 14 s, still under the 20 s test and 30 s hook timeout); a cut id waits too, then still asks | v1.3.9–1.3.10 |
| R-11 | test_protocol "list_changed after read-only off" receives the notification twice on this PC (2 of 4 runs, also before R-10; the pre-R-10 comparison run broke on a locked temp config.json): flaky, find the double trigger (config watcher?) | open |
| R-8 | list_mail with no folder and several accounts lists every account's inbox (merged newest first, each mail names its folder, per-inbox unread); "<account>/inbox" resolves through that store's default folder (IMAP inbox is "Gelen Kutusu"); list_accounts gives each inbox path. A Gmail added to the same Outlook was never read | v1.3.7 |
| R-7 | Reconnect after an Outlook restart: the cached COM object is dropped when Outlook's PID changes or a method call fails; 0x800706BA / 0x80010108 / 0x800706BE and "information store could not be opened" reconnect and repeat the call once (GetItemFromID always; a write tool only before `Start-Write`). Protocol tests cover classification, the one retry and the write guard | v1.3.6 |
| R-6 | read_mail with a wrong or cut id says so with a copy hint; list_mail unread_only with no result gives a `hint` naming folders with unread mail | v1.3.6 |
| R-5 | WSL launcher restored (owner: the plugin must work for everyone who installs it, also from WSL projects under `/mnt/c`, e.g. the claude-gemini-bridge desktop app). `tools/gen-launch.py` writes `.mcp.json`/`hooks.json` again; v1.2.0's other changes kept | v1.3.0 |
| R-4 | Directory-ready v1.2.0: server and hook start with `powershell.exe -File ${CLAUDE_PLUGIN_ROOT}/...` (gen-launch launcher removed; WSL now needs a Linux-side project), `engines` dropped, hook text without allow/approve or backslash escapes, server lines <= 200 chars, env reads through one helper. Tests: protocol 332/332 Windows and WSL, live 128/128 | v1.2.0 |
| REL-1 | Public repo `SerkanGezici/outlook-local` (one clean commit, noreply author); old history kept private in `outlook-local-dev` | 90f194b |
| REL-3a | GitHub release v1.1.0 with `outlook-local-1.1.0.mcpb` | release v1.1.0 |
| V1-1 | v1.0 core: plugin packaging, send hook, settings folder (kill switch + read-only), tool annotations, `search_contacts`, `strip_quoted`, `/brief`, `outlook-doctor`, portable tests, CI | f329341 |
| V1-2 | Review fixes: hook time limit, session-aware Outlook check, strict config (unknown key = read-only), `strip_quoted` forwards and header detection, EX addresses, `list_changed` | 2d9882f |
| V1-3 | Review round 2: exact (ordinal) argument keys and tool names, unknown arguments refused, already-sent and recurring meetings refused, move to Outbox/Drafts refused, `strip_quoted` needs a Subject line and only cuts a quoted tail | review-fixes commit |
| V1-4 | Real sends to the owner's own addresses (2026-11-26): `send_mail` (default account and `from_account`) and `send_meeting_invite` delivered; re-send refused. Found and fixed: `create_draft` left a hidden inspector open, so `Send()` failed with E_INVALIDARG (also in the old private server); reading the Outbox stopped a queued mail from being sent, so the Outbox is now never read or searched | real-send commit |
| F-11 | `allow_send` (config, `OUTLOOK_MCP_ALLOW_SEND`, Desktop "Allow sending" switch): drafts yes, sending off | allow_send commit |
| V1-5 | Plugin installed from the local marketplace (user scope) in Claude Desktop on Windows; the PreToolUse hook ran with `${CLAUDE_PLUGIN_ROOT}` and asked before `send_mail` in auto mode (fake draft id, nothing sent). Old user-scope `outlook` server removed on Windows (WSL keeps its own) | 2026-11-26 |
| R-3 | WSL support in the plugin itself: one launcher (`tools/gen-launch.py`, exec form) for server and hook maps the Linux plugin path to `\\wsl.localhost\<distro>` or `X:\`; `engines` >= 2.1.139. Verified: protocol tests in Windows and WSL (331 each), plugin installed in WSL Claude Code 2.1.332, server connected, hook answered `ask` in a headless session | v1.1.0 |
| F-1 | `get_thread` | 2d9882f |
| F-2 | `list_mail` paging | 2d9882f |
| F-3 | `from_account` (+ `list_accounts`) | 2d9882f |
| F-4 | `mark_mail`, `move_mail`, `delete_mail` (Deleted Items only) + hook | 2d9882f |
| F-5 | `list_calendars`, shared calendars (`owner`), `free_busy` | 2d9882f |
| F-6 | `create_event`, `send_meeting_invite` | 2d9882f |
| F-7 | `config.json` `attachment_roots`, `save_root` | 2d9882f |
| F-8 | `/triage`, `/reply` | docs/commands commit |
| R-1 | `.mcpb` Claude Desktop extension + CI artifact | docs/commands commit |
| R-2 | Windows PowerShell 5.1 (PowerShell 7 no longer required) | 2d9882f |
| R-4 | Turkish README | docs/commands commit |
