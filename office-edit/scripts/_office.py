"""Office through COM from PowerShell, with a time limit and UTF-8 output.

The script runs in a background job: if Office waits on a dialog nobody can see, only the
hidden Office processes started by this call are ended after the limit (a window the user
opened meanwhile is left alone), which also frees the job. Output is UTF-8 because Office
reports errors in the user's language, which the console code page would garble.

When the call ends, an Office it started that is still running hidden after a short wait is
ended too. Told to quit, Office normally goes within seconds; one that stays has no window, so
the next file the user double-clicks opens in it and seems to close at once.

PowerPoint runs one copy at a time: a script that asks for it while the user has it open is
given the user's copy. The scripts quit PowerPoint only when no PowerPoint with a window was
running when they started (OFFICE_USER_HAS_IT), so the user's own copy and their open
presentations are never closed.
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
$env:OFFICE_USER_HAS_IT = if (Get-Process IMAGE -ErrorAction SilentlyContinue |
  Where-Object { $_.MainWindowHandle -ne 0 }) { '1' } else { '0' }
$job = Start-Job -ScriptBlock ([scriptblock]::Create($env:OFFICE_SCRIPT))
$done = Wait-Job $job -Timeout LIMIT
if (-not $done) {
  Get-Process IMAGE -ErrorAction SilentlyContinue |
    Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force
  Stop-Job $job
}
Receive-Job $job 2>&1 | ForEach-Object { "$_" }   # all of it, or how far it got
Remove-Job $job -Force                            # the job's process lets go of Office here
if (-not $done) { Write-Output 'TIMEOUT' }
else {
  # an Office this call started and that is still there, hidden, after the grace time is ended
  $until = (Get-Date).AddSeconds(GRACE)
  do {
    $left = @(Get-Process IMAGE -ErrorAction SilentlyContinue |
      Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 })
    if (-not $left.Count) { break }
    Start-Sleep -Milliseconds 300
  } while ((Get-Date) -lt $until)
  $left | Stop-Process -Force -ErrorAction SilentlyContinue
}
"""

_KILL_HIDDEN = """
$t0 = [DateTime]::FromFileTimeUtc([long]$env:OFFICE_T0).ToLocalTime()
$until = (Get-Date).AddSeconds([double]$env:OFFICE_GRACE)
do {
  $left = @(Get-Process IMAGE -ErrorAction SilentlyContinue |
    Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 })
  if (-not $left.Count) { break }
  Start-Sleep -Milliseconds 300
} while ((Get-Date) -lt $until)
$left | Stop-Process -Force -ErrorAction SilentlyContinue
"""


def available() -> bool:
    return os.name == "nt"


def run(script: str, image: str, env: dict[str, str], limit: int = 240, grace: float = 3) -> tuple[str, bool]:
    """(output, timed out). Paths travel in env, never in the script text, so a file name
    cannot inject PowerShell. image is the Office process name (POWERPNT, WINWORD, EXCEL).
    A script that starts PowerPoint quits it only when $env:OFFICE_USER_HAS_IT is not '1'."""
    wrapper = _GUARD.replace("LIMIT", str(int(limit))).replace("IMAGE", image).replace("GRACE", str(float(grace)))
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


def user_has(image: str) -> bool:
    """Whether the user has this Office program open with a window."""
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                        f"if (Get-Process {image} -ErrorAction SilentlyContinue | Where-Object {{ $_.MainWindowHandle -ne 0 }})"
                        " { 'yes' }"], capture_output=True, text=True, timeout=60)
    return "yes" in (r.stdout or "")


def end_left_hidden(image: str, since: float, grace: float = 3) -> None:
    """After a call that started Office itself: wait up to `grace` seconds for the hidden
    instances of image started since `since` (seconds since the epoch) to go, then end them."""
    _kill_hidden(image, since, grace)


def _kill_hidden(image: str, since: float, grace: float = 0) -> None:
    """End hidden instances of image started since `since` (seconds since the epoch), after
    waiting up to `grace` seconds for them to go by themselves."""
    t0 = int(since * 10_000_000) + 116_444_736_000_000_000   # as a Windows file time
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", _KILL_HIDDEN.replace("IMAGE", image)],
                   capture_output=True, env={**os.environ, "OFFICE_T0": str(t0), "OFFICE_GRACE": str(grace)},
                   timeout=60 + grace)
