"""Minimal MCP stdio client for the tests. Runs from Windows Python or from WSL (via the .exe shells)."""
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SERVER = ROOT / "server" / "outlook-mcp.ps1"
HOOK = ROOT / "hooks" / "confirm-send.ps1"
ON_WSL = sys.platform.startswith("linux") and "microsoft" in os.uname().release.lower()
TIMEOUT = 120


def shells():
    """PowerShell executables to test with: OUTLOOK_MCP_TEST_SHELLS="powershell.exe,pwsh" or every one found.

    powershell.exe (Windows PowerShell 5.1) comes first: the plugin starts the server with it.
    """
    wanted = os.environ.get("OUTLOOK_MCP_TEST_SHELLS")
    names = wanted.split(",") if wanted else ["powershell.exe", "pwsh.exe" if ON_WSL else "pwsh"]
    found = [n.strip() for n in names if shutil.which(n.strip())]
    if not found:
        raise SystemExit("no PowerShell found (powershell.exe or pwsh)")
    return found


def win_path(p):
    """Path as PowerShell (a Windows process) sees it."""
    if ON_WSL:
        return subprocess.check_output(["wslpath", "-w", str(p)], text=True).strip()
    return str(p)


def local_path(win):
    """A Windows path as this Python process can open it."""
    if ON_WSL:
        return Path(subprocess.check_output(["wslpath", "-u", win], text=True).strip())
    return Path(win)


def ps_env(**variables):
    """Environment with extra variables passed through to the Windows process (also from WSL)."""
    env = dict(os.environ)
    for name, value in variables.items():
        is_path = isinstance(value, Path)
        env[name] = str(value)
        if ON_WSL:
            # /p translates a Linux path to a Windows path for the .exe.
            entry = f"{name}/p" if is_path else name
            env["WSLENV"] = ":".join(x for x in (env.get("WSLENV"), entry) if x)
    return env


def pwsh(cmd, shell=None, env=None):
    return subprocess.run([shell or shells()[0], "-NoProfile", "-NonInteractive", "-Command", cmd],
                          capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)


def server_env(settings_dir=None, **extra):
    """Environment for the server; settings_dir overrides %USERPROFILE%\\.outlook-mcp."""
    if settings_dir is not None:
        extra["OUTLOOK_MCP_HOME"] = Path(settings_dir)
    return ps_env(**extra)


def windows_folder(name):
    """A Windows special folder (UserProfile, MyDocuments, ...) as a Windows path."""
    return pwsh(f"[Environment]::GetFolderPath('{name}')").stdout.strip()


def run_library(shell, script, data=None, env=None):
    """Load the server's functions without its loop, run `script` and return its JSON output.

    `data` is passed as $data (parsed from a temporary JSON file, so no quoting problems).
    """
    with tempfile.TemporaryDirectory() as tmp:
        data_file = Path(tmp) / "data.json"
        data_file.write_text(json.dumps(data if data is not None else {}, ensure_ascii=False), encoding="utf-8")
        cmd = ("$ErrorActionPreference='Stop'; $env:OUTLOOK_MCP_NO_MAIN='1'; "
               f". '{win_path(SERVER)}'; "
               f"$data = ConvertFrom-JsonText ([IO.File]::ReadAllText('{win_path(data_file)}')); "
               f"$result = & {{ {script} }}; ConvertTo-JsonText $result 10")
        out = subprocess.run([shell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", cmd],
                             capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    if out.returncode != 0 or not out.stdout.strip():
        raise RuntimeError(f"library call failed ({shell}): {out.stderr[-800:]}")
    return json.loads(out.stdout)


def launch_command(kind, shell, root=None):
    """The command Claude Code runs for the server ("mcp") or the hook ("hook"), as the plugin declares it.

    ${CLAUDE_PLUGIN_ROOT} becomes the plugin folder the way Claude Code sees it: a Windows path on
    Windows, a Linux path in WSL (so the launcher's WSL branch runs too). `root` overrides it.
    """
    if kind == "mcp":
        spec = json.loads((ROOT / ".mcp.json").read_text(encoding="utf-8"))["mcpServers"]["outlook"]
    else:
        spec = json.loads((ROOT / "hooks" / "hooks.json").read_text(encoding="utf-8"))["hooks"]["PreToolUse"][0]["hooks"][0]
    plugin_root = str(root or ROOT)
    args = [a.replace("${CLAUDE_PLUGIN_ROOT}", plugin_root) for a in spec["args"]]
    if kind == "mcp":
        # Claude Code expands ${VAR:-default} in .mcp.json. In the hook it stays literal: the launcher's
        # fallback (current directory, then wsl.exe) is what runs there.
        args = [a.replace("${WSL_DISTRO_NAME:-}", os.environ.get("WSL_DISTRO_NAME", "")) for a in args]
    return [shell] + args


class Client:
    def __init__(self, shell=None, env=None, root=None):
        self.shell = shell or shells()[0]
        self.proc = subprocess.Popen(
            launch_command("mcp", self.shell, root),
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=sys.stderr,
            text=True, encoding="utf-8", bufsize=1, env=env)
        self.next_id = 0
        self.notes = []  # notifications the server sent (no id)
        # A reader thread instead of select(): select() does not work on pipes on Windows.
        self.lines = queue.Queue()
        threading.Thread(target=self._pump, daemon=True).start()

    def _pump(self):
        for line in self.proc.stdout:
            self.lines.put(line)
        self.lines.put(None)

    def readline(self, timeout=TIMEOUT):
        try:
            line = self.lines.get(timeout=timeout)
        except queue.Empty:
            raise TimeoutError(f"no answer within {timeout} s")
        if line is None:
            raise RuntimeError("server closed stdout")
        return json.loads(line)

    def collect_notes(self, timeout=2):
        """Wait up to `timeout` seconds for notifications; return all collected so far."""
        try:
            while True:
                msg = self.readline(timeout)
                if "id" in msg:
                    raise AssertionError(f"unexpected response {msg}")
                self.notes.append(msg)
        except TimeoutError:
            pass
        return self.notes

    def write_raw(self, text):
        self.proc.stdin.write(text + "\n")
        self.proc.stdin.flush()

    def send(self, method, params=None, notify=False):
        msg = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            msg["params"] = params
        if not notify:
            self.next_id += 1
            msg["id"] = self.next_id
        self.write_raw(json.dumps(msg, ensure_ascii=False))
        if notify:
            return None
        while True:
            resp = self.readline()
            if "id" not in resp and "method" in resp:
                self.notes.append(resp)  # a notification can arrive before our response
                continue
            assert resp.get("id") == msg["id"], resp
            return resp

    def initialize(self):
        init = self.send("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                        "clientInfo": {"name": "test", "version": "1"}})
        self.send("notifications/initialized", notify=True)
        return init

    def tools(self):
        return {t["name"]: t for t in self.send("tools/list")["result"]["tools"]}

    def call(self, name, **args):
        res = self.send("tools/call", {"name": name, "arguments": args})["result"]
        text = res["content"][0]["text"]
        if res.get("isError"):
            return None, text
        return json.loads(text), None

    def call_many(self, calls):
        """Write every tools/call first, then read the answers (what a client does for parallel calls)."""
        ids = []
        for name, args in calls:
            self.next_id += 1
            ids.append(self.next_id)
            self.write_raw(json.dumps({"jsonrpc": "2.0", "id": self.next_id, "method": "tools/call",
                                       "params": {"name": name, "arguments": args}}, ensure_ascii=False))
        answers = {}
        while len(answers) < len(ids):
            resp = self.readline()
            if "id" not in resp:
                self.notes.append(resp)
                continue
            res = resp["result"]
            text = res["content"][0]["text"]
            answers[resp["id"]] = (None, text) if res.get("isError") else (json.loads(text), None)
        return [answers[i] for i in ids]

    def close(self):
        self.proc.stdin.close()
        self.proc.wait(timeout=30)


class Checks:
    def __init__(self):
        self.failures = []
        self.prefix = ""

    def check(self, cond, label, detail=""):
        label = self.prefix + label
        print(("PASS " if cond else "FAIL ") + label + (f" — {detail}" if detail and not cond else ""), flush=True)
        if not cond:
            self.failures.append(label)

    def skip(self, label, reason):
        print(f"SKIPPED {self.prefix}{label} — {reason}", flush=True)

    def finish(self):
        print(f"\n{'ALL PASS' if not self.failures else 'FAILED: ' + ', '.join(self.failures)}")
        return 1 if self.failures else 0


def refused(err, needle):
    return err is not None and needle in err
