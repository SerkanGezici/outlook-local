#!/usr/bin/env python3
"""Write the plugin's .mcp.json and hooks/hooks.json from one launcher.

Both the MCP server and the PreToolUse hook are PowerShell scripts started with Windows PowerShell.
Claude Code may run on Windows (the plugin folder is a Windows path) or inside WSL (the plugin folder
is a Linux path such as /home/me/.claude/plugins/cache/...). powershell.exe cannot open a Linux path,
so the launcher turns it into \\\\wsl.localhost\\<distro>\\... before it runs the script.

The launcher goes in exec form (command + args, no shell): the same bytes work under Git Bash,
PowerShell and bash. The plugin root is placed in a single-quoted here-string, so quotes or spaces in
the path cannot break the command. Run: python tools/gen-launch.py [--check]
"""
import json
import sys
from pathlib import Path

PLUGIN = Path(__file__).resolve().parent.parent / "plugins" / "outlook-local"

# ${WSL_DISTRO_NAME:-} names the WSL distro Claude Code runs in (empty on Windows). Claude Code expands it
# in .mcp.json; where it stays literal (hook args) the launcher ignores it and looks the distro up.
LAUNCHER = r"""$ErrorActionPreference = 'Stop'
function Find-WslRoot($names, $path) {
  foreach ($d in ($names | ForEach-Object { "$_".Trim() } | Where-Object { $_ -match '^[A-Za-z0-9._-]+$' } | Select-Object -Unique)) {
    foreach ($share in '\\wsl.localhost\', '\\wsl$\') {
      $p = $share + $d + $path.Replace('/', '\')
      if (Test-Path -LiteralPath $p) { return $p }
    }
  }
  return $null
}
try {
$root = @'
${CLAUDE_PLUGIN_ROOT}
'@
$hint = @'
${WSL_DISTRO_NAME:-}
'@
  if ($root -match '^/mnt/([a-zA-Z])(/.*)?$') {
    $root = $Matches[1] + ':' + ($Matches[2] + '/').Replace('/', '\')
  } elseif ($root.StartsWith('/')) {
    $names = @($hint)
    $cd = [Environment]::CurrentDirectory
    if ($cd.StartsWith('\\wsl')) { $names += $cd.Split('\')[3] }
    $hit = Find-WslRoot $names $root
    if (-not $hit) { $hit = Find-WslRoot (@(wsl.exe -l -q) -replace "`0", '') $root }
    if (-not $hit) { throw ('cannot open ' + $root + ' from Windows (WSL)') }
    $root = $hit
  }
  $script = Join-Path $root '{SCRIPT}'
  if (-not (Test-Path -LiteralPath $script)) { throw ('missing ' + $script) }
} catch {
  $why = ("$_" -replace '[^A-Za-z0-9 .,:/_()-]', ' ')
{ONFAIL}
}
& $script"""

# The hook must never fail open: if it cannot start, it still asks the user (a hook that exits with an
# error counts as "no decision" and the tool would run without a prompt).
ONFAIL = {
    "server": "  [Console]::Error.WriteLine('outlook-local: ' + $why); exit 1",
    "hook": ("  [Console]::Out.Write('{\"hookSpecificOutput\":{\"hookEventName\":\"PreToolUse\",\"permissionDecision\":\"ask\","
             "\"permissionDecisionReason\":\"outlook-local could not start its confirmation check (' + $why + '). "
             "Check this Outlook action yourself before you allow it.\"}}'); exit 0"),
}

PS_ARGS = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command"]


def launcher(script):
    kind = "hook" if script.startswith("hooks") else "server"
    return LAUNCHER.replace("{SCRIPT}", script).replace("{ONFAIL}", ONFAIL[kind])


def mcp_json():
    return {"mcpServers": {"outlook": {
        "command": "powershell.exe",
        "args": PS_ARGS + [launcher("server\\outlook-mcp.ps1")],
    }}}


def hooks_json():
    return {
        "description": "Ask the user before every Outlook send, meeting invitation, move and delete, naming what is affected.",
        "hooks": {"PreToolUse": [{
            "matcher": "mcp__.*outlook.*__(send_mail|send_meeting_invite|move_mail|delete_mail)",
            "hooks": [{
                "type": "command",
                "command": "powershell.exe",
                "args": PS_ARGS + [launcher("hooks\\confirm-send.ps1")],
                "timeout": 30,
            }],
        }]},
    }


def render(obj):
    return json.dumps(obj, indent=2, ensure_ascii=True) + "\n"


FILES = {PLUGIN / ".mcp.json": mcp_json, PLUGIN / "hooks" / "hooks.json": hooks_json}


def main():
    check = "--check" in sys.argv
    stale = []
    for path, make in FILES.items():
        text = render(make())
        if check:
            if path.read_text(encoding="utf-8") != text:
                stale.append(path.name)
        else:
            path.write_text(text, encoding="utf-8", newline="\n")
            print(f"wrote {path}")
    if stale:
        print("out of date (run python tools/gen-launch.py): " + ", ".join(stale))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
