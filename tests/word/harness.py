"""Ask Microsoft Word, on a development machine that has it, what it makes of a .docx.

Works from WSL: the files are copied to a Windows temp folder and a PowerShell script drives Word
through COM. ``available()`` is False anywhere else (CI included), and the tests that need Word skip.

``ask(files)`` takes ``{name: docx bytes}`` and returns, per name::

    {"opened": True, "pages": 3, "revisions": 2, "comments": 1,
     "paragraphs": [{"text": "p0", "number": "1.1", "in_table": False}, ...]}

or ``{"opened": False, "error": "..."}`` when Word refused the file. A paragraph's ``number`` is Word's
``ListFormat.ListString`` ("" when it has none). A file with tracked changes also gets ``accepted``:
the same list after Word accepted every change (paragraphs joined or gone as Word joins and removes them). Word is opened without repair, so a file it would
offer to repair counts as refused. ``pdf=True`` also returns Word's PDF of each file as bytes.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import uuid

_SCRIPT = r"""
param($dir)
$ErrorActionPreference = 'Stop'
$out = @{}
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  foreach ($f in Get-ChildItem -Path $dir -Filter *.docx) {
    $r = @{}
    try {
      # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate,
      #      Revert, WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible, OpenAndRepair)
      $d = $w.Documents.Open($f.FullName, $false, $true, $false, '', '', $false, '', '', 0, 65001, $true, $false)
      $r.opened = $true
      $r.pages = $d.ComputeStatistics(2)
      $r.revisions = $d.Revisions.Count
      $r.comments = $d.Comments.Count
      $ps = New-Object System.Collections.ArrayList
      foreach ($p in $d.Paragraphs) {
        $t = $p.Range.Text
        if ($null -eq $t) { $t = '' }
        [void]$ps.Add(@{ text = $t.TrimEnd([char]13, [char]7); number = [string]$p.Range.ListFormat.ListString;
                         in_table = [bool]$p.Range.Information(12) })
      }
      $r.paragraphs = $ps
      if ($d.Revisions.Count -gt 0) {
        $d.AcceptAllRevisions()
        $as = New-Object System.Collections.ArrayList
        foreach ($p in $d.Paragraphs) {
          $t = $p.Range.Text
          if ($null -eq $t) { $t = '' }
          [void]$as.Add(@{ text = $t.TrimEnd([char]13, [char]7); number = [string]$p.Range.ListFormat.ListString })
        }
        $r.accepted = $as
      }
      if (Test-Path "$dir\want-pdf") { $d.ExportAsFixedFormat("$dir\$($f.BaseName).pdf", 17) }
      $d.Close($false)
    } catch {
      $r.opened = $false
      $r.error = $_.Exception.Message
    }
    $out[$f.BaseName] = $r
  }
} finally { $w.Quit() }
[IO.File]::WriteAllText("$dir\result.json", ($out | ConvertTo-Json -Depth 6 -Compress), (New-Object Text.UTF8Encoding $false))
"""


def available() -> bool:
    return bool(shutil.which("powershell.exe") and shutil.which("wslpath")
                and os.path.exists("/mnt/c/Program Files/Microsoft Office/root/Office16/WINWORD.EXE"))


def _win_temp() -> tuple[str, str]:
    """A fresh folder in the Windows temp folder, as (Windows path, WSL path)."""
    base = subprocess.run(["powershell.exe", "-NoProfile", "-Command", "[IO.Path]::GetTempPath()"],
                          capture_output=True, text=True, check=True, timeout=60).stdout.strip()
    win = base + "casa-docx-word-" + uuid.uuid4().hex[:12]
    wsl = subprocess.run(["wslpath", win], capture_output=True, text=True, check=True).stdout.strip()
    os.makedirs(wsl)
    return win, wsl


def ask(files: dict[str, bytes], *, pdf: bool = False, timeout: int = 600) -> dict:
    win, wsl = _win_temp()
    try:
        for name, data in files.items():
            with open(os.path.join(wsl, name + ".docx"), "wb") as fh:
                fh.write(data)
        with open(os.path.join(wsl, "ask.ps1"), "w", encoding="utf-8") as fh:
            fh.write(_SCRIPT)
        if pdf:
            open(os.path.join(wsl, "want-pdf"), "w").close()
        subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        win + "\\ask.ps1", win], capture_output=True, text=True, check=True, timeout=timeout)
        with open(os.path.join(wsl, "result.json"), encoding="utf-8-sig") as fh:
            result = json.load(fh)
        if pdf:
            for name in files:
                path = os.path.join(wsl, name + ".pdf")
                if os.path.exists(path):
                    with open(path, "rb") as fh:
                        result[name]["pdf"] = fh.read()
        return result
    finally:
        shutil.rmtree(wsl, ignore_errors=True)
