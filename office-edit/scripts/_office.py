"""Office through COM from PowerShell, with a time limit and UTF-8 output.

The script runs in a background job: if Office waits on a dialog nobody can see, the job is
stopped after the limit and only the hidden Office processes started by this call are ended
(a window the user opened meanwhile is left alone). Output is UTF-8 because Office reports
errors in the user's language, which the console code page would garble.
"""

from __future__ import annotations

import os
import subprocess

_GUARD = """
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$t0 = Get-Date
$job = Start-Job -ScriptBlock ([scriptblock]::Create($env:OFFICE_SCRIPT))
if (Wait-Job $job -Timeout LIMIT) { Receive-Job $job 2>&1 | ForEach-Object { "$_" } }
else {
  Stop-Job $job
  Get-Process IMAGE -ErrorAction SilentlyContinue |
    Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force
  Write-Output 'TIMEOUT'
}
Remove-Job $job -Force
"""


def available() -> bool:
    return os.name == "nt"


def run(script: str, image: str, env: dict[str, str], limit: int = 240) -> tuple[str, bool]:
    """(output, timed out). Paths travel in env, never in the script text, so a file name
    cannot inject PowerShell. image is the Office process name (POWERPNT, WINWORD, EXCEL)."""
    wrapper = _GUARD.replace("LIMIT", str(int(limit))).replace("IMAGE", image)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", wrapper],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=limit + 60, env={**os.environ, **env, "OFFICE_SCRIPT": script})
    except (subprocess.TimeoutExpired, OSError) as e:
        return f"PowerShell did not run ({type(e).__name__})", False
    out = (r.stdout or "") + (r.stderr or "")
    return out, any(line.strip() == "TIMEOUT" for line in out.splitlines())
