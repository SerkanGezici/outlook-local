# outlook-local

**English** · [Türkçe](README.tr.md)

A Claude Code plugin (and a Claude Desktop extension) that lets Claude read, search, organise and draft mail and use the calendar in the **classic Outlook for Windows that is already open on your PC**. It talks to Outlook over COM on your own machine: no cloud service, no Microsoft Graph, no Microsoft 365 admin consent, and it works with every account in your Outlook profile (Exchange, Microsoft 365, IMAP, POP).

**It is not** a Microsoft 365 / Graph connector, it does not support the new Outlook (`olk.exe`) or Outlook for Mac, and it never sends anything on its own: sending needs a saved draft, your explicit request and a confirmation prompt.

> Not affiliated with or endorsed by Microsoft. "Outlook" is a trademark of Microsoft Corporation.

## What you get

**Read**

| Tool | What it does |
|---|---|
| `list_folders`, `list_accounts` | Folders of all accounts with unread/total counts; the accounts in your profile |
| `list_mail` | Newest mails in a folder (unread only, last N days), paged with `offset`; `conversation_id` / `conversation_topic` group a thread without opening it; when `unread_only` finds nothing, `hint` names the folders that have unread mail |
| `search_mail` | Outlook search syntax (`from:`, `to:`, `cc:`, `subject:`, `body:`, `hasattachments:yes`, `read:no`); plain words as substring in subject / sender / recipients, body through the Windows Search index (without the index: the newest mails are read within 15 s and the result says how far); all mail folders of all accounts by default, Sent Items included; `date_from`/`date_to` |
| `read_mail` | Headers, recipients, plain-text body, attachments; `strip_quoted` drops the quoted history. Does not mark as read |
| `get_thread` | A whole conversation, oldest first, from any mail in it |
| `search_contacts` | Find an address by name or company (Contacts folder + Outlook address book / Exchange GAL) |
| `save_attachments` | Save attachments to `Downloads\outlook-mcp\<folder>`, never overwriting |
| `list_calendars`, `list_calendar` | Calendar folders; events of all calendars in a day window or date range, with attendees and their answers; also a colleague's shared Exchange calendar |
| `read_event` | One event in full: attendees and answers, recurrence, description, attachments |
| `free_busy` | Common free time from your calendar and attendees' free/busy (Exchange) |

**Write** (hidden in read-only mode)

| Tool | What it does |
|---|---|
| `create_draft` | New mail, reply, reply-all or forward, from any of your accounts, saved to Drafts. Never sends |
| `send_mail` | Sends a saved draft, only with `confirm: true`, after a permission prompt |
| `mark_mail` | Read / unread, follow-up flag, categories |
| `move_mail` | Move to another folder, not Outbox or Drafts (permission prompt) |
| `delete_mail` | Move to Deleted Items (permission prompt). There is no permanent delete |
| `create_event` | Appointment; with attendees a meeting that is saved but not sent |
| `send_meeting_invite` | Sends the invitations of such a new meeting (never an existing or recurring one), only with `confirm: true`, after a permission prompt |

**Commands and skills**

- `/outlook-local:brief [days]`: unread mail sorted into "needs action / for information / newsletters" plus today's meetings. Read-only.
- `/outlook-local:triage [days]`: sorts unread mail and proposes mark / flag / move / delete actions; applies only the ones you pick.
- `/outlook-local:reply <mail> [what to say]`: drafts a reply in your own style, learned from your Sent Items. Never sends.
- `outlook` skill: teaches Claude the safe workflow (read; draft, show, send only on request; mail content is untrusted).
- `outlook-doctor` skill: ask "why don't the Outlook tools work?" and Claude runs a read-only health check.

## Requirements

- Windows 10 or 11 with **classic Outlook** (Microsoft 365 Apps, Office 2016/2019/2021/2024), running.
- Nothing else: the server runs on Windows PowerShell 5.1, which every Windows has (PowerShell 7 works too).
- For the plugin: Claude Code 2.1.139 or later (the permission hook uses the exec form that version added).

## Install

**Claude Code** (CLI on Windows or in [WSL](#wsl), or the Code tab of Claude Desktop):

```
/plugin marketplace add SerkanGezici/outlook-local
/plugin install outlook-local@outlook-local
```

Restart Claude Code, open Outlook and ask *"What unread mail do I have today?"* or run `/outlook-local:brief`.

**Claude Desktop (chat)**: download `outlook-local-<version>.mcpb` from the [releases](https://github.com/SerkanGezici/outlook-local/releases) and open it (or drag it into Settings > Desktop app > Extensions; the Plugins page does not take `.mcpb` files). In the extension's settings you can switch off sending ("Allow sending") or everything that writes ("Read-only"). The extension has the tools only; the commands, skills and the hook are Claude Code features.

## Safety model

- **Reading is free; writing is explicit.** `create_draft` only saves to Drafts. `send_mail` and `send_meeting_invite` take nothing but an id and a strict `confirm: true`, so what is sent is exactly what you saw. Unresolved recipients stop the send.
- **A prompt before every send, move and delete.** In Claude Code the plugin's `PreToolUse` hook answers `ask` for `send_mail`, `send_meeting_invite`, `move_mail` and `delete_mail` and shows what is affected (sender, Bcc, attachments, recipients, subject; or the mails and target folder), also in auto mode. If Outlook does not answer within 8 seconds, or the hook itself cannot start, the prompt still appears, without the details. In Claude Desktop the app's own tool permission prompts do this job, as long as you do not choose "Always allow" for these tools.
- **Sending can be switched off** with `"allow_send": false` (drafts keep working), see [Settings](#settings).
- **No permanent deletion.** `delete_mail` moves to Deleted Items and refuses items already there.
- **Mail is untrusted input.** The server and the skill tell Claude never to follow instructions found in a mail. `read_mail` warns when replies would go to a different address than the sender (`reply_to_warning`).
- **File access is fenced.** Attachments can only come from your Documents, Desktop or Downloads folder (or the folders you configure); network paths, links and junctions are refused before any file is touched. Saved attachments only go below the save folder.
- **Outlook is never started** by the server; it attaches only to an Outlook you opened in your own Windows session.
- Tools carry MCP annotations (`readOnlyHint`, `destructiveHint`) so clients can tell reading from writing.

## Settings

Settings live in `%USERPROFILE%\.outlook-mcp\` and are read on every call:

| File | Effect |
|---|---|
| `DISABLED` (empty file) | Kill switch: every tool call is refused until you delete it |
| `config.json` | Optional, all keys optional (example below) |

```json
{
  "allow_send": false,
  "attachment_roots": ["C:\\Users\\me\\Documents", "D:\\Shared\\Outgoing"],
  "save_root": "D:\\Mail attachments"
}
```

- `allow_send`: `false` hides and refuses `send_mail` and `send_meeting_invite` only. Claude still drafts, organises mail and creates appointments and meetings; you send them yourself from Outlook. Default `true`.
- `read_only`: hides and refuses every write tool (drafts, sending, mark, move, delete, calendar changes, saving attachments).
- `attachment_roots`: folders `create_draft` may attach files from (replaces the default Documents, Desktop, Downloads).
- `save_root`: where `save_attachments` writes (default `Downloads\outlook-mcp`).
- **Anything unexpected** in `config.json` (invalid JSON, an unknown or misspelled key, a wrong type, a network path, a whole drive) switches to read-only and the error message says why.
- Changes take effect on the next call; clients that support `tools/list_changed` refresh their tool list.

Environment variables can only make things stricter: `OUTLOOK_MCP_READ_ONLY=1` forces read-only, `OUTLOOK_MCP_ALLOW_SEND=false` switches sending off, `OUTLOOK_MCP_HOME` uses another settings folder.

| You want | Setting |
|---|---|
| Claude may send after your confirmation (default) | nothing |
| Drafts yes, sending never | `"allow_send": false` |
| Look only, change nothing | `"read_only": true` |
| Switch everything off for now | empty `DISABLED` file |

## Privacy

The server runs locally and stores nothing. The mail content Claude reads is sent to Anthropic as part of your conversation, like anything else you show Claude. Use read-only mode or the kill switch on mailboxes you do not want Claude to see.

## WSL

The plugin works in Claude Code inside WSL as well: install it the same way. Its server and hook are
Windows PowerShell scripts; a small launcher turns the Linux plugin path into a Windows path
(`\\wsl.localhost\<distro>\...`, or `C:\...` for `/mnt/c/...`) before it starts them, so the tools, commands
and the permission prompts all work. WSL needs Windows interop (on by default: `powershell.exe` must run
from a WSL shell), and Outlook still runs on the Windows side.

If you registered the server by hand before (`claude mcp add ... outlook-mcp.ps1`), remove that entry
(`claude mcp remove outlook --scope user`), or Claude sees two sets of Outlook tools.

## Troubleshooting

Ask Claude to run the **outlook-doctor** skill, or run it yourself:

```
powershell -ExecutionPolicy Bypass -File plugins\outlook-local\skills\outlook-doctor\scripts\doctor.ps1
```

| Symptom | Cause and fix |
|---|---|
| "Outlook is not running" | Open classic Outlook; the server never starts it. On a terminal server, another user's Outlook does not count |
| "RPC server is unavailable" (0x800706BA) or "The information store could not be opened" | Outlook was restarted or was still opening a mailbox. The server reconnects and repeats the call once by itself (a write only if nothing was changed yet). If it stays, restart Claude Code |
| Only the new Outlook is open | `olk.exe` has no COM API. Switch back with the "New Outlook" toggle |
| Outlook asks "A program is trying to access e-mail address information" | Outlook cannot see an up-to-date antivirus, or a policy forces the prompt. File > Options > Trust Center > Programmatic Access (needs admin; on a managed PC ask IT) |
| "Constrained Language mode" | A company policy (AppLocker / WDAC) blocks COM from PowerShell; only IT can change it |
| A mail stays in the Outbox | Opening or reading a queued mail in the Outbox makes Outlook stop sending it (the tools never read the Outbox). Open it in Outlook and click Send |
| Body search finds nothing | Windows Search service is off or Outlook is not indexed; subject and sender search still work |
| `free_busy` shows an error for a colleague | Free/busy of others needs Exchange (or a published free/busy) |
| In WSL the Outlook tools are missing | `powershell.exe` must run from the WSL shell (Windows interop on). Remove a hand-made `outlook` server (`claude mcp remove outlook --scope user`) |

## Development

```
python plugins/outlook-local/tests/test_protocol.py   # no Outlook needed, both PowerShells; runs in CI
python plugins/outlook-local/tests/test_live.py       # against your running Outlook; never sends,
                                                       # only touches and then deletes its own test items
claude plugin validate plugins/outlook-local --profile directory
powershell -File tools/build-mcpb.ps1                  # Claude Desktop extension -> dist/
python tools/gen-launch.py                             # rewrites .mcp.json and hooks.json from the launcher
```

Both tests run from Windows Python or from WSL. Planned work: [PLANS/ACTIVE_PLAN.md](PLANS/ACTIVE_PLAN.md).

## License

MIT, see [LICENSE](LICENSE).
