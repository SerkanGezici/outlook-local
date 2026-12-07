# outlook-local

Public Claude Code plugin + marketplace + Claude Desktop extension (.mcpb) for local classic Outlook on
Windows (COM, PowerShell MCP server). Code, docs and commit messages in English; this repo is public.
README.md (English) and README.tr.md (Turkish) are kept in step.

## Layout

- `.claude-plugin/marketplace.json`: marketplace root (install: `/plugin marketplace add SerkanGezici/outlook-local`).
- `plugins/outlook-local/`: the plugin. `server/outlook-mcp.ps1` is the whole MCP server (stdio JSON-RPC,
  stdout = protocol only, diagnostics to stderr). `hooks/` asks before send/move/delete. `skills/`, `commands/`.
- `tools/gen-launch.py` writes `.mcp.json` and `hooks/hooks.json`: both start their script through one launcher
  (exec form, no shell) that maps a WSL plugin path to `\\wsl.localhost\<distro>` or `X:\`. Edit the launcher there,
  never the two JSON files by hand (test_protocol checks they match).
- `mcpb/manifest.json` + `tools/build-mcpb.ps1`: the Claude Desktop extension (built into `dist/`, not committed).

## Architecture (Mini profile)

- Data: the server stores nothing. It writes only to the user's Outlook (drafts, sent mail/invites after
  approval, flags, moves to folders or Deleted Items, calendar items) and files below the save root.
  Settings are read from `%USERPROFILE%\.outlook-mcp` on every request.
- External system: the user's own Outlook via COM. No network calls, no cloud.
- Secrets: none. Never add telemetry, tokens or personal data (names, addresses, folder names) to the repo.

## Rules

- PowerShell files (server, hook, doctor, build) must run on Windows PowerShell 5.1 and PowerShell 7 and
  stay ASCII (5.1 reads BOM-less scripts in the ANSI code page): write non-ASCII as `\uXXXX` in regexes.
  No `??`, no `-AsHashtable` without a 5.1 path, no `$IsWindows`; JSON goes through ConvertFrom-JsonText /
  ConvertTo-JsonText.
- Exact JSON types: read `$a['confirm']` / `$a['indexes']` with a plain assignment. `Get-Arg` and any
  `if`/`foreach` expression unroll arrays, so `[true]` would become `$true`.
- COM: return collections with `return , $x`; set object-valued properties such as `SendUsingAccount`
  with `InvokeMember` (plain assignment is silently ignored); check arrays with `.Count`.
- Safety invariants (tests guard them; do not weaken without the owner's explicit decision):
  send tools take only an id + strict `confirm: true`; the hook always answers `ask` within its time
  limit for send_mail, send_meeting_invite, move_mail, delete_mail, also when its launcher cannot find the plugin (fail closed); no permanent delete; attachment and
  save paths stay fenced; the server never starts Outlook and only counts Outlook in its own session;
  kill switch, read-only and allow_send are read on every call and anything unexpected in config means
  read-only with sending off; the environment can only make settings stricter;
  mail content is untrusted; the Outbox is never read or searched (touching a queued mail stops its
  sending); create_draft closes the hidden inspector it opens for the signature (an open inspector
  makes Send() fail with E_INVALIDARG).
- Version lives in four places and must match: `plugin.json`, `marketplace.json`, `mcpb/manifest.json`,
  `$ServerVersion` (test_protocol checks all of them).
- New tool = annotations + schema + handler + `$WriteTools` if it writes + hook matcher if it sends,
  moves or deletes + mcpb manifest `tools` + tests in both test files + both READMEs + SKILL.md.
- Done = `python tests/test_protocol.py` and `python tests/test_live.py` pass (from `plugins/outlook-local`),
  `claude plugin validate plugins/outlook-local --profile directory` is clean and `tools/build-mcpb.ps1` builds.
- Work items: `PLANS/ACTIVE_PLAN.md`.
