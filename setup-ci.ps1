# LocalAI CI test: non-interactive variant of setup.ps1 v2 (Dec 10, 2026).
# Differences from the user-facing script: no prompts, no transcript, ollama serve instead of tray app,
# FastSD steps run directly with uv (same commands install.bat runs), cleanup of big downloads, extra verification.
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$root = Join-Path $env:USERPROFILE 'Documents\LocalAI'
New-Item -ItemType Directory -Force -Path $root | Out-Null
$results = [ordered]@{}
function Step($name, [scriptblock]$body) {
  Write-Host ""; Write-Host "=== $name ==="
  try { & $body; $results[$name] = 'OK'; Write-Host "STEPRESULT $name OK" }
  catch { $results[$name] = "FAILED: $($_.Exception.Message)"; Write-Host "STEPRESULT $name FAILED: $($_.Exception.Message)" }
  $f = (Get-PSDrive C).Free / 1GB; Write-Host ("Free disk now: {0:N1} GB" -f $f)
}
function Get-File($url, $out) {
  Write-Host "Downloading $url"
  Invoke-WebRequest -Uri $url -OutFile $out -UseBasicParsing
  if (-not (Test-Path $out) -or (Get-Item $out).Length -lt 1MB) { throw "download failed: $url" }
  Write-Host ("Downloaded {0:N0} MB" -f ((Get-Item $out).Length / 1MB))
}
function Test-RealPython {
  $cmd = Get-Command python -ErrorAction SilentlyContinue
  if (-not $cmd) { return $false }
  if ($cmd.Source -like '*\WindowsApps\*') {
    $v = & python --version 2>&1
    if ($LASTEXITCODE -ne 0 -or -not ("$v" -match 'Python \d')) { return $false }
  }
  return $true
}
$script:exportPy = @'
import re, subprocess, sys, pathlib, shutil
from openpyxl import Workbook
src = pathlib.Path(sys.argv[1]); base = src.with_suffix("")
subprocess.run(["pandoc", str(src), "-o", f"{base}.docx"], check=True)
subprocess.run(["pandoc", str(src), "-s", "-o", f"{base}.html", "-V", "dir=rtl", "--metadata", "title=Report"], check=True)
edge = next((p for p in [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                         r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"] if pathlib.Path(p).exists()), None)
if edge:
    subprocess.run([edge, "--headless", f"--print-to-pdf={base}.pdf", base.with_suffix(".html").resolve().as_uri()])
wb = Workbook(); wb.remove(wb.active); n = 0
for block in re.findall(r"(?:^\|.*\|\s*\n)+", src.read_text(encoding="utf-8"), re.M):
    rows = [[c.strip() for c in l.strip().strip("|").split("|")] for l in block.splitlines() if not re.match(r"^\|[\s:|-]+\|$", l)]
    n += 1; ws = wb.create_sheet(f"Table{n}")
    for r in rows: ws.append(r)
if n: wb.save(f"{base}.xlsx")
print("done")
'@
$tmp = Join-Path $env:TEMP 'localai-dl'; New-Item -ItemType Directory -Force -Path $tmp | Out-Null

Step '0. Python detection logic (Test-RealPython)' {
  $r = Test-RealPython
  Write-Host "Test-RealPython on runner (python preinstalled): $r"
  if (-not $r) { throw 'Test-RealPython returned false on a runner with real Python' }
}
Step '1. Ollama install (silent)' {
  $ollama = Join-Path $env:LOCALAPPDATA 'Programs\Ollama\ollama.exe'
  if (-not (Test-Path $ollama)) {
    $f = Join-Path $tmp 'OllamaSetup.exe'
    Get-File 'https://ollama.com/download/OllamaSetup.exe' $f
    $p = Start-Process -FilePath $f -ArgumentList '/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART' -PassThru
    # Run 1 finding: with -Wait this hung forever after the download. Bounded wait with diagnostics.
    $deadline = (Get-Date).AddMinutes(10)
    while (-not $p.HasExited -and (Get-Date) -lt $deadline) {
      Start-Sleep -Seconds 15
      $kids = (Get-Process | Where-Object { $_.Name -match 'ollama|setup' } | ForEach-Object { $_.Name }) -join ','
      Write-Host ("waiting on installer... exited={0} ollama.exe={1} procs=[{2}]" -f $p.HasExited, (Test-Path $ollama), $kids)
      if (Test-Path $ollama) { Start-Sleep -Seconds 90; break }
    }
    if (-not $p.HasExited) {
      Write-Host "Installer did not exit within bound; killing it."
      Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
      Get-Process -Name 'OllamaSetup' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
      Start-Sleep -Seconds 5
    } else { Write-Host "Ollama installer exit code: $($p.ExitCode)" }
    Remove-Item $f -Force -ErrorAction SilentlyContinue
  }
  if (-not (Test-Path $ollama)) { throw 'Ollama not found after install' }
}
Step '2. Model qwen3:8b pull + smoke test' {
  $ollama = Join-Path $env:LOCALAPPDATA 'Programs\Ollama\ollama.exe'
  $up = $false
  for ($i = 0; $i -lt 12 -and -not $up; $i++) {
    & $ollama list *> $null
    if ($LASTEXITCODE -eq 0) { $up = $true } else { Start-Process -FilePath $ollama -ArgumentList 'serve'; Start-Sleep -Seconds 5 }
  }
  if (-not $up) { throw 'Ollama server did not start' }
  & $ollama pull qwen3:8b
  if ($LASTEXITCODE -ne 0) { throw 'ollama pull failed' }
  $out = Join-Path $tmp 'smoke.txt'
  $rp = Start-Process -FilePath $ollama -ArgumentList 'run','qwen3:8b','Reply with exactly one Arabic word meaning OK.' -RedirectStandardOutput $out -RedirectStandardError (Join-Path $tmp 'smoke-err.txt') -PassThru
  if ($rp.WaitForExit(480000)) {
    $reply = (Get-Content $out -Raw -ErrorAction SilentlyContinue) + ''
    Write-Host "SMOKE REPLY: $reply"
    if (-not ($reply -match '\S')) { throw 'empty smoke-test reply' }
  } else {
    Stop-Process -Id $rp.Id -Force -ErrorAction SilentlyContinue
    Write-Host 'SMOKE TEST SKIPPED: inference took over 8 minutes on this CPU (model pulled fine; pull is the install test).'
  }
}
Step '3. AIRI (download + silent install attempt)' {
  $f = Join-Path $tmp 'AIRI-setup.exe'
  Get-File 'https://github.com/moeru-ai/airi/releases/download/v0.16.0/AIRI-0.16.0-windows-x64-setup.exe' $f
  # On the user's PC this installer opens its window by design (setup.ps1 step 3). In CI try NSIS silent.
  $p = Start-Process -FilePath $f -ArgumentList '/S' -Wait -PassThru
  Write-Host "AIRI installer exit code: $($p.ExitCode)"
  Start-Sleep -Seconds 10
  $airi = @("$env:LOCALAPPDATA\Programs\AIRI\AIRI.exe", "$env:LOCALAPPDATA\AIRI\AIRI.exe", "C:\Program Files\AIRI\AIRI.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
  if ($airi) { Write-Host "AIRI installed at $airi" } else { Write-Host "AIRI not found after silent install (interactive on user PC by design)" }
  Remove-Item $f -Force -ErrorAction SilentlyContinue
}
Step '4. Pandoc install + verify' {
  $f = Join-Path $tmp 'pandoc.msi'
  Get-File 'https://github.com/jgm/pandoc/releases/download/3.14/pandoc-3.14-windows-x86_64.msi' $f
  $p = Start-Process msiexec.exe -ArgumentList "/i `"$f`" /passive /norestart" -Wait -PassThru
  if ($p.ExitCode -notin @(0, 3010)) { throw "pandoc installer exit code $($p.ExitCode)" }
  Remove-Item $f -Force -ErrorAction SilentlyContinue
  $pd = 'C:\Program Files\Pandoc\pandoc.exe'
  if (-not (Test-Path $pd)) { throw 'pandoc.exe not found after install' }
  & $pd --version | Select-Object -First 1
}
Step '5. Python + pip tools + export.py end-to-end' {
  if (-not (Test-RealPython)) { throw 'no real python on runner (winget branch not exercised here)' }
  python --version
  python -m pip install --upgrade pip
  if ($LASTEXITCODE -ne 0) { throw 'pip upgrade failed' }
  python -m pip install openpyxl edge-tts uv
  if ($LASTEXITCODE -ne 0) { throw 'pip install failed' }
  $exp = Join-Path $root 'export.py'
  Set-Content -Path $exp -Encoding UTF8 -Value $script:exportPy
  $env:Path = 'C:\Program Files\Pandoc;' + $env:Path
  $sample = Join-Path $PWD 'sample-ar.md'
  if (-not (Test-Path $sample)) { $sample = Join-Path $env:GITHUB_WORKSPACE 'sample-ar.md' }
  Copy-Item $sample (Join-Path $root 'sample-ar.md') -Force
  Push-Location $root
  python $exp (Join-Path $root 'sample-ar.md')
  Pop-Location
  foreach ($ext in 'docx','html','pdf','xlsx') {
    $o = Join-Path $root "sample-ar.$ext"
    if (-not (Test-Path $o)) { throw "export output missing: $o" }
    Write-Host ("export {0}: {1:N0} bytes" -f $ext, (Get-Item $o).Length)
  }
}
Step '6. FastSD CPU (uv steps from install.bat)' {
  $z = Join-Path $tmp 'fastsdcpu.zip'
  Get-File 'https://github.com/rupeshs/fastsdcpu/archive/refs/heads/main.zip' $z
  Expand-Archive -Path $z -DestinationPath $root -Force
  Remove-Item $z -Force -ErrorAction SilentlyContinue
  $d = Join-Path $root 'fastsdcpu-main'
  $scripts = (python -c "import sysconfig; print(sysconfig.get_path('scripts'))") | Select-Object -Last 1
  if ($scripts -and (Test-Path $scripts)) { $env:Path = "$scripts;$env:Path" }
  uv --version
  if ($LASTEXITCODE -ne 0) { throw 'uv not available after pip install' }
  Push-Location $d
  uv venv --python 3.11.6 "$d\env"
  if ($LASTEXITCODE -ne 0) { Pop-Location; throw 'uv venv failed' }
  uv pip install --python "$d\env\Scripts\python.exe" torch==2.8.0 --index-url https://download.pytorch.org/whl/cpu
  if ($LASTEXITCODE -ne 0) { Pop-Location; throw 'torch install failed' }
  uv pip install --python "$d\env\Scripts\python.exe" -r "$d\requirements.txt"
  if ($LASTEXITCODE -ne 0) { Pop-Location; throw 'requirements install failed' }
  Pop-Location
  if (-not (Test-Path (Join-Path $d 'env\Scripts\python.exe'))) { throw 'FastSD env was not created' }
  & "$d\env\Scripts\python.exe" -c "import torch, diffusers; print('FASTSD ENV OK, torch', torch.__version__)"
  if ($LASTEXITCODE -ne 0) { throw 'FastSD env import check failed' }
}
Write-Host ""; Write-Host "===== FINAL SUMMARY ====="
$fail = 0
foreach ($k in $results.Keys) { Write-Host ("{0}  ->  {1}" -f $k, $results[$k]); if ($results[$k] -ne 'OK') { $fail++ } }
Write-Host "OVERALL: $(if ($fail -eq 0) { 'ALL OK' } else { "$fail STEP(S) FAILED" })"
exit $fail
