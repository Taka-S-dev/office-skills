"""Office through COM from PowerShell, with a time limit and UTF-8 output.

The script runs in a background job: if Office waits on a dialog nobody can see, only the
hidden Office processes started by this call are ended after the limit (a window the user
opened meanwhile is left alone), which also frees the job. Output is UTF-8 because Office
reports errors in the user's language, which the console code page would garble.
"""

from __future__ import annotations

import os
import subprocess
import time

# Office is ended before the job is stopped: a job blocked inside a COM call (a hidden dialog)
# does not stop while Office still waits, and Stop-Job then waits with it.
_GUARD = """
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$t0 = Get-Date
$job = Start-Job -ScriptBlock ([scriptblock]::Create($env:OFFICE_SCRIPT))
if (Wait-Job $job -Timeout LIMIT) { Receive-Job $job 2>&1 | ForEach-Object { "$_" } }
else {
  Get-Process IMAGE -ErrorAction SilentlyContinue |
    Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force
  Stop-Job $job
  Receive-Job $job 2>&1 | ForEach-Object { "$_" }   # how far it got
  Write-Output 'TIMEOUT'
}
Remove-Job $job -Force
"""

_KILL_HIDDEN = """
$t0 = [DateTime]::FromFileTimeUtc([long]$env:OFFICE_T0).ToLocalTime()
Get-Process IMAGE -ErrorAction SilentlyContinue |
  Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force
"""


def available() -> bool:
    return os.name == "nt"


def run(script: str, image: str, env: dict[str, str], limit: int = 240) -> tuple[str, bool]:
    """(output, timed out). Paths travel in env, never in the script text, so a file name
    cannot inject PowerShell. image is the Office process name (POWERPNT, WINWORD, EXCEL)."""
    wrapper = _GUARD.replace("LIMIT", str(int(limit))).replace("IMAGE", image)
    started = time.time()
    try:
        p = subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-Command", wrapper],
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
                             errors="replace", env={**os.environ, **env, "OFFICE_SCRIPT": script})
    except OSError as e:
        return f"PowerShell did not run ({type(e).__name__})", False
    try:
        stdout, stderr = p.communicate(timeout=limit + 60)
    except subprocess.TimeoutExpired:
        # The guard itself is stuck. Ending only its process is not enough: the job's process
        # holds the output pipe open and communicate() would wait for it forever.
        _kill_tree(p.pid)
        _kill_hidden(image, started)
        try:
            stdout, stderr = p.communicate(timeout=15)
        except subprocess.TimeoutExpired:
            stdout, stderr = "", ""
        return (stdout or "") + (stderr or "") + "\nTIMEOUT", True
    out = (stdout or "") + (stderr or "")
    return out, any(line.strip() == "TIMEOUT" for line in out.splitlines())


def _kill_tree(pid: int) -> None:
    subprocess.run(["taskkill", "/T", "/F", "/PID", str(pid)], capture_output=True)


def _kill_hidden(image: str, since: float) -> None:
    """End hidden instances of image started since `since` (seconds since the epoch)."""
    t0 = int(since * 10_000_000) + 116_444_736_000_000_000   # as a Windows file time
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", _KILL_HIDDEN.replace("IMAGE", image)],
                   capture_output=True, env={**os.environ, "OFFICE_T0": str(t0)}, timeout=60)
