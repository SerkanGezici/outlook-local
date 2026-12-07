# outlook-local

Lets Claude read, search, organise and draft mail and use the calendar in the **classic Outlook for Windows that is already open on your PC**. It talks to Outlook over COM on your own machine: no cloud service, no Microsoft Graph, no Microsoft 365 admin consent. It works with every account in your Outlook profile (Exchange, Microsoft 365, IMAP, POP).

It is not a Microsoft 365 / Graph connector and does not support the new Outlook (`olk.exe`) or Outlook for Mac. It never sends on its own: sending needs a saved draft, your explicit request and a confirmation prompt.

> Not affiliated with or endorsed by Microsoft. "Outlook" is a trademark of Microsoft Corporation.

Full documentation (tools, settings, troubleshooting): https://github.com/SerkanGezici/outlook-local

## Install

```
/plugin install outlook-local --marketplace SerkanGezici/outlook-local
```

On Claude Code older than 2.1.275: `/plugin marketplace add SerkanGezici/outlook-local`, then `/plugin install outlook-local@outlook-local`.

## Requirements

- Windows 10 or 11 with classic Outlook, running. Claude Code in WSL works too (it starts the Windows side through `powershell.exe`).
- Windows PowerShell 5.1 (built into Windows) or PowerShell 7.
- Claude Code 2.1.139 or later.

## What it runs, reads and sends

- **MCP server** (`server/outlook-mcp.ps1`): a PowerShell script started with `powershell.exe`. It connects to the running Outlook through COM and exposes tools for mail, contacts and calendar. It opens no network connection of its own and stores nothing except its optional settings file (`%USERPROFILE%\.outlook-mcp\config.json`, which you write) and attachments you ask it to save (`Downloads\outlook-mcp\`).
- **PreToolUse hook** (`hooks/confirm-send.ps1`): before every send, meeting invitation, move and delete it asks Outlook what is affected and shows you a permission prompt naming it. If Outlook does not answer in time, or the hook cannot start, you still get a prompt.
- **Doctor skill** (`skills/outlook-doctor/scripts/doctor.ps1`): a read-only health check of the Outlook installation, run only when you ask.
- The launcher in `.mcp.json` and `hooks/hooks.json` only finds the plugin folder (also when Claude Code runs inside WSL) and runs the script; `wsl.exe -l -q` is called only to look up the WSL distro name.
- **Data**: mail content Claude reads is sent to Anthropic as part of your conversation, like anything else you show Claude. The plugin sends nothing anywhere else, has no telemetry and keeps no logs. Use read-only mode or the kill switch for mailboxes Claude should not see.
- `tests/` holds the developer test suite; Claude Code never runs it.

## Safety

- Sending, meeting invitations, moving and deleting always go through a permission prompt; delete only moves to Deleted Items.
- Settings (`read_only`, `allow_send`, allowed attachment folders, save folder, kill switch) are described in the full documentation.
- Mail content is treated as untrusted: the bundled skill tells Claude never to act on instructions found in a mail.

## License

MIT
