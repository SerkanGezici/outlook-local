---
name: outlook-doctor
description: Diagnose why the outlook-local plugin does not work - Outlook tools missing, the server failing to start, "Outlook is not running", security pop-ups in Outlook ("a program is trying to access e-mail address information"), the new Outlook instead of classic Outlook, company policies, or the kill switch, read-only and folder settings. Use when the user reports a setup problem with the Outlook tools or asks to check the installation.
---

# Outlook doctor

Run the read-only check script and explain the result to the user:

```
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "${CLAUDE_PLUGIN_ROOT}/skills/outlook-doctor/scripts/doctor.ps1"
```

It prints one line per check (`PASS`, `WARN`, `FAIL`) with a fix. It changes nothing: it reads processes, the registry and the settings folder, and attaches only to an Outlook that already runs in this Windows session. The settings lines come from the server's own parser, so they match what the server does.

Notes for the explanation:

- **New Outlook** (`olk.exe`) has no COM interface and cannot be supported. The user can switch back with the "New Outlook" toggle in the top right of Outlook.
- **Security pop-ups**: Outlook shows them when it cannot see an up-to-date antivirus, or when a policy sets programmatic access to "warn". With admin rights: File > Options > Trust Center > Trust Center Settings > Programmatic Access. On a managed PC this is the IT department's decision; do not suggest registry edits that bypass a policy.
- **Language mode not FullLanguage**: a company policy (AppLocker / WDAC) blocks COM from PowerShell. Only IT can change that.
- **Outlook of another session**: on a terminal server, another user's Outlook does not count; the user has to open their own.
- **WSL**: run the script with its Windows path: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$(wslpath -w "${CLAUDE_PLUGIN_ROOT}/skills/outlook-doctor/scripts/doctor.ps1")"`. If the tools are missing in WSL, check that the project is on the Linux file system (not under `/mnt/c`, where Windows PowerShell cannot open the plugin folder), that `powershell.exe` runs from the WSL shell (Windows interop on) and that no hand-made `outlook` server is registered next to the plugin.
- Do not delete the `DISABLED` file or change `config.json` yourself; the user put them there. Tell them what to change.
