"""Driving Word, Excel and PowerPoint through COM from Python, safely.

run_script() runs a PowerShell script in a job with a time limit: a hidden dialog (repair,
password, conversion) makes an Office process wait forever, so on the limit the hidden
instances it started are ended (which frees the job) and the job is stopped. When the script
ends, an instance it started that is still running hidden after a short wait is ended too: the
next file the user double-clicks would open in it and seem to close at once. PowerPoint runs
one copy at a time, so a script given the user's open copy does not quit it
($env:OFFICE_USER_HAS_IT). The script and every path travel in environment variables, never
in the command line.

convert_legacy() turns a .doc / .xls / .ppt into its x-format in a temporary folder, with
Office when it is installed (macros disabled, read-only) and LibreOffice otherwise.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

LIMIT_S = 240

_GUARD = """
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$t0 = Get-Date
$env:OFFICE_USER_HAS_IT = if (Get-Process IMAGE -ErrorAction SilentlyContinue |
  Where-Object { $_.MainWindowHandle -ne 0 }) { '1' } else { '0' }
$job = Start-Job -ScriptBlock ([scriptblock]::Create($env:OFFICE_SCRIPT))
$done = Wait-Job $job -Timeout LIMIT
if ($done) { Receive-Job $job 2>$null }
else {
  # only hidden instances started by this call: a window the user opened meanwhile is left alone
  Get-Process IMAGE -ErrorAction SilentlyContinue |
    Where-Object { $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force
  Stop-Job $job
  Receive-Job $job 2>$null   # how far it got
  Write-Output 'TIMEOUT'
}
Remove-Job $job -Force
if ($done) {
  # told to quit, Office goes within seconds; one this call started that is still there, hidden,
  # would take the next file the user double-clicks and show nothing: it is ended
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


def _guarded(wrapper: str, image: str, env: dict[str, str], limit: int) -> tuple[str, str]:
    """Run the guard; (stdout, stderr). If the guard itself is stuck past its limit, its whole
    process tree and the hidden Office instances started since are ended: stopping only the
    guard leaves the job's process holding the output pipe, and reading it would never end."""
    started = time.time()
    p = subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-Command", wrapper],
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
                         errors="replace", env={**os.environ, **env})
    try:
        out, err = p.communicate(timeout=limit + 60)
        return out or "", err or ""
    except subprocess.TimeoutExpired:
        subprocess.run(["taskkill", "/T", "/F", "/PID", str(p.pid)], capture_output=True)
        t0 = int(started * 10_000_000) + 116_444_736_000_000_000   # as a Windows file time
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                        "$t0 = [DateTime]::FromFileTimeUtc([long]$env:OFFICE_T0).ToLocalTime(); "
                        f"Get-Process {image} -ErrorAction SilentlyContinue | Where-Object "
                        "{ $_.StartTime -ge $t0 -and $_.MainWindowHandle -eq 0 } | Stop-Process -Force"],
                       capture_output=True, env={**os.environ, "OFFICE_T0": str(t0)}, timeout=60)
        try:
            out, err = p.communicate(timeout=15)
        except subprocess.TimeoutExpired:
            out, err = "", ""
        return (out or "") + "\nTIMEOUT", err or ""


def run_script(script: str, image: str, env: dict[str, str], limit: int = LIMIT_S, grace: float = 3) -> str:
    """stdout of the script; 'TIMEOUT' in it when Office had to be stopped. An Office it started
    and left running hidden is ended after `grace` seconds."""
    wrapper = _GUARD.replace("LIMIT", str(int(limit))).replace("IMAGE", image).replace("GRACE", str(float(grace)))
    stdout, _ = _guarded(wrapper, image, {**env, "OFFICE_SCRIPT": script}, limit)
    # UTF-8 output (set above): in the console's code page a Japanese message fails to decode
    # and Python hands back no stdout at all
    out = stdout
    if "TIMEOUT" in out:
        print(f"[office] {image.title()} did not answer within {limit} s (a hidden dialog?); stopped it", file=sys.stderr)
    return out


_RELEASE = """
  foreach ($o in @($doc, $app)) { if ($o) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) } }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
"""

# every Open argument is given: COM from PowerShell cannot skip one. A placeholder password makes a
# protected file fail at once instead of waiting on a prompt nobody can see.
_CONVERT = {
    ".doc": ("WINWORD", """
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Word.Application
try {
  $app.Visible = $false; $app.DisplayAlerts = 0; $app.AutomationSecurity = 3
  $doc = $app.Documents.Open($env:OFFICE_SRC, $false, $true, $false, '_', '_', $false, '_', '_', 0, 65001, $false, $false, 0, $true)
  $doc.SaveAs2($env:OFFICE_OUT, 16)
  $doc.Close(0)
  Write-Output 'OK'
} finally { $app.Quit()
""" + _RELEASE + "}", ".docx", "docx"),
    ".xls": ("EXCEL", """
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Excel.Application
try {
  $app.Visible = $false; $app.DisplayAlerts = $false; $app.AutomationSecurity = 3
  $doc = $app.Workbooks.Open($env:OFFICE_SRC, 0, $true, 5, '_', '_', $true)
  $doc.SaveAs($env:OFFICE_OUT, 51)
  $doc.Close($false)
  Write-Output 'OK'
} finally { $app.Quit()
""" + _RELEASE + "}", ".xlsx", "xlsx"),
    ".ppt": ("POWERPNT", """
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
  $app.AutomationSecurity = 3
  $doc = $app.Presentations.Open($env:OFFICE_SRC, -1, 0, 0)
  $doc.SaveAs($env:OFFICE_OUT, 24)
  $doc.Close()
  Write-Output 'OK'
} finally { if ($env:OFFICE_USER_HAS_IT -ne '1') { $app.Quit() }   # never the user's own PowerPoint
""" + _RELEASE + "}", ".pptx", "pptx"),
}


def convert_legacy(src: Path) -> tuple[Path, Path, str] | None:
    """(converted file, temporary folder to remove afterwards, how) or None."""
    ext = src.suffix.lower()
    if ext not in _CONVERT:
        return None
    image, script, new_ext, lo_fmt = _CONVERT[ext]
    tmp = Path(tempfile.mkdtemp(prefix="office_legacy_"))
    out = tmp / (src.stem + new_ext)
    if sys.platform == "win32":
        try:
            run_script(script, image, {"OFFICE_SRC": str(src.resolve()), "OFFICE_OUT": str(out.resolve())})
        except (subprocess.TimeoutExpired, OSError):
            pass
        if out.exists() and out.stat().st_size:
            return out, tmp, f"converted to {new_ext} by Microsoft Office"
    so = shutil.which("soffice") or (r"C:\Program Files\LibreOffice\program\soffice.exe"
                                      if Path(r"C:\Program Files\LibreOffice\program\soffice.exe").exists() else None)
    if so:
        try:
            subprocess.run([so, "--headless", "--convert-to", lo_fmt, "--outdir", str(tmp), str(src.resolve())],
                           capture_output=True, text=True, timeout=LIMIT_S)
        except (subprocess.TimeoutExpired, OSError):
            pass
        if out.exists() and out.stat().st_size:
            return out, tmp, f"converted to {new_ext} by LibreOffice"
    shutil.rmtree(tmp, ignore_errors=True)
    return None
