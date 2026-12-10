# Local AI Assistant setup. Standalone: not connected to any school platform. Free, official downloads only.
# v3.1 (Dec 10, 2026): asks WHERE to install (any drive/folder, default C:\LocalAI) and puts everything movable there.
# Built on v3, which passed a full end-to-end test on a real Windows machine (all 7 steps OK).
# Self-contained: downloads everything itself. No file from the old zip is needed.
param(
  [string]$InstallRoot = '',      # used by automated tests; normal users get the question instead
  [switch]$NonInteractive         # used by automated tests; skips all pauses
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Write-Host "Local AI Assistant setup (Ollama + Qwen3 8B + AIRI + image + export tools)" -ForegroundColor Green
Write-Host ""

# ---- Ask where to install -------------------------------------------------
if (-not $InstallRoot) { $InstallRoot = "$env:LOCALAI_INSTALL_ROOT" }
if (-not $InstallRoot -and -not $NonInteractive) {
  Write-Host "Everything that can be moved goes into ONE folder you choose (default C:\LocalAI)." -ForegroundColor Cyan
  Write-Host "Examples: D:\LocalAI or E:\AI - type the folder, or just press Enter for the default."
  $answer = Read-Host "Install folder [C:\LocalAI]"
  $InstallRoot = if ($answer.Trim()) { $answer.Trim() } else { 'C:\LocalAI' }
}
if (-not $InstallRoot) { $InstallRoot = 'C:\LocalAI' }
$InstallRoot = $InstallRoot.TrimEnd('\')
if ($InstallRoot -notmatch '^[A-Za-z]:\\') { Write-Host "Please give a full path starting with a drive letter, like D:\LocalAI" -ForegroundColor Red; exit 1 }
if ($InstallRoot -match ' ') { Write-Host "Please choose a folder path WITHOUT spaces (the AIRI installer cannot handle them)." -ForegroundColor Red; exit 1 }
$driveLetter = $InstallRoot.Substring(0,1).ToUpper()
if (-not (Get-PSDrive -Name $driveLetter -ErrorAction SilentlyContinue)) { Write-Host "Drive ${driveLetter}: does not exist on this PC." -ForegroundColor Red; exit 1 }
New-Item -ItemType Directory -Force -Path $InstallRoot | Out-Null

# ---- Folder plan ------------------------------------------------------------
$OllamaDir = Join-Path $InstallRoot 'Ollama'           # Ollama app itself
$ModelsDir = Join-Path $InstallRoot 'ollama-models'    # the 5+ GB AI models
$AiriDir   = Join-Path $InstallRoot 'AIRI'             # AIRI app
$PandocDir = Join-Path $InstallRoot 'Pandoc'           # Pandoc
$FastSdDir = Join-Path $InstallRoot 'fastsdcpu-main'   # image generation + its big Python env
$CacheDir  = Join-Path $InstallRoot 'cache'            # pip / uv / model-download caches
$tmp       = Join-Path $InstallRoot '_dl'              # temporary downloads, deleted at the end
New-Item -ItemType Directory -Force -Path $tmp,$CacheDir | Out-Null
$log = Join-Path $InstallRoot 'setup-log.txt'
Start-Transcript -Path $log -Append | Out-Null

Write-Host ""; Write-Host "Install plan:" -ForegroundColor Cyan
Write-Host "  Goes to $InstallRoot  : Ollama app, AI models (5+ GB), AIRI, Pandoc, image generator, caches, this log"
Write-Host "  Stays on C no matter what: Python (~250 MB), Microsoft Edge (already part of Windows), small app settings"
$free = (Get-PSDrive -Name $driveLetter).Free / 1GB
if ($free -lt 40) {
  Write-Host ("Warning: only {0:N0} GB free on ${driveLetter}:. Recommended 40 GB." -f $free) -ForegroundColor Yellow
  if (-not $NonInteractive) { $a = Read-Host "Continue anyway? (y/n)"; if ($a -ne 'y') { Stop-Transcript | Out-Null; exit 1 } }
}

# ---- Caches and model folders follow the chosen drive ----------------------
foreach ($kv in @(@('OLLAMA_MODELS', $ModelsDir), @('PIP_CACHE_DIR', "$CacheDir\pip"), @('UV_CACHE_DIR', "$CacheDir\uv"), @('HF_HOME', "$CacheDir\hf"))) {
  [Environment]::SetEnvironmentVariable($kv[0], $kv[1], 'User')   # remembered for all future windows
  Set-Item -Path "env:$($kv[0])" -Value $kv[1]                    # and for this window right now
}

$results = @{}
function Step($name, [scriptblock]$body) {
  Write-Host ""; Write-Host "=== $name ===" -ForegroundColor Cyan
  try { & $body; $results[$name] = 'OK' } catch { $results[$name] = "FAILED: $($_.Exception.Message)"; Write-Host "FAILED: $($_.Exception.Message)" -ForegroundColor Red }
}
function Get-File($url, $out) {
  Write-Host "Downloading $url"
  Invoke-WebRequest -Uri $url -OutFile $out -UseBasicParsing
  if (-not (Test-Path $out) -or (Get-Item $out).Length -lt 1MB) { throw "download failed: $url" }
}
function Test-RealPython {
  # False when only the Microsoft Store alias stub exists (fresh Windows has a fake python.exe that opens the Store).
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

Step '1. Ollama (local model engine)' {
  $ollama = Join-Path $OllamaDir 'ollama.exe'
  $defaultOllama = Join-Path $env:LOCALAPPDATA 'Programs\Ollama\ollama.exe'
  if (-not (Test-Path $ollama) -and (Test-Path $defaultOllama)) {
    Write-Host "Ollama is already installed on C; using it. Only the models folder moves to $ModelsDir."
    $script:OllamaExe = $defaultOllama
  } else {
    if (-not (Test-Path $ollama)) {
      $f = Join-Path $tmp 'OllamaSetup.exe'
      Get-File 'https://ollama.com/download/OllamaSetup.exe' $f
      $p = Start-Process -FilePath $f -ArgumentList '/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART',"/DIR=`"$OllamaDir`"" -PassThru
      # The installer can hang open after finishing (found in CI testing, Dec 10). Bound the wait:
      # once ollama.exe exists, give it 90s to exit cleanly, then close it.
      $deadline = (Get-Date).AddMinutes(10)
      while (-not $p.HasExited -and (Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 15
        if (Test-Path $ollama) { Start-Sleep -Seconds 90; break }
      }
      if (-not $p.HasExited) {
        Write-Host "Ollama installer stayed open; closing it (files are copied by then)." -ForegroundColor Yellow
        Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
        Get-Process -Name 'OllamaSetup' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 5
      }
      Remove-Item $f -Force -ErrorAction SilentlyContinue
    }
    if (-not (Test-Path $ollama)) { throw 'Ollama not found after install' }
    $script:OllamaExe = $ollama
  }
}
Step '2. Model qwen3:8b (about 5.2 GB, saved under the chosen folder)' {
  $ollama = $script:OllamaExe
  # The pull needs the Ollama server; start it and wait for it.
  $up = $false
  for ($i = 0; $i -lt 12 -and -not $up; $i++) {
    & $ollama list *> $null
    if ($LASTEXITCODE -eq 0) { $up = $true } else {
      if ($NonInteractive) { Start-Process -FilePath $ollama -ArgumentList 'serve' }
      else { $app = Join-Path (Split-Path $ollama) 'ollama app.exe'; if (Test-Path $app) { Start-Process -FilePath $app } }
      Start-Sleep -Seconds 5
    }
  }
  if (-not $up) { throw 'Ollama server did not start. Open the Ollama app, then run this setup again.' }
  & $ollama pull qwen3:8b
  if ($LASTEXITCODE -ne 0) { throw 'ollama pull failed' }
}
Step '3. AIRI (3D desktop companion + voice chat)' {
  $airiExe = Join-Path $AiriDir 'AIRI.exe'
  if (-not (Test-Path $airiExe)) {
    $f = Join-Path $tmp 'AIRI-setup.exe'
    Get-File 'https://github.com/moeru-ai/airi/releases/download/v0.16.0/AIRI-0.16.0-windows-x64-setup.exe' $f
    # NSIS silent install into the chosen folder. /D must be last and unquoted.
    $p = Start-Process -FilePath $f -ArgumentList '/S', "/D=$AiriDir" -Wait -PassThru
    Write-Host "AIRI installer exit code: $($p.ExitCode)"
    Start-Sleep -Seconds 10
    Remove-Item $f -Force -ErrorAction SilentlyContinue
  }
  if (-not (Test-Path $airiExe)) {
    # fall back: maybe it went to the default folder
    $airiExe = @("$env:LOCALAPPDATA\Programs\AIRI\AIRI.exe", "$env:LOCALAPPDATA\AIRI\AIRI.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
  }
  if (-not $airiExe) { throw 'AIRI.exe not found after install' }
  Write-Host "AIRI installed at $airiExe"
}
Step '4. Pandoc (Word/PDF export)' {
  $pandocExe = Join-Path $PandocDir 'pandoc.exe'
  if (-not (Test-Path $pandocExe)) {
    $f = Join-Path $tmp 'pandoc.msi'
    Get-File 'https://github.com/jgm/pandoc/releases/download/3.14/pandoc-3.14-windows-x86_64.msi' $f
    $p = Start-Process msiexec.exe -ArgumentList "/i `"$f`" APPLICATIONFOLDER=`"$PandocDir`" /passive /norestart" -Wait -PassThru
    if ($p.ExitCode -notin @(0, 3010)) { throw "pandoc installer exit code $($p.ExitCode)" }
    Remove-Item $f -Force -ErrorAction SilentlyContinue
  }
  if (-not (Test-Path $pandocExe)) { throw 'pandoc.exe not found after install' }
  $env:Path = "$PandocDir;$env:Path"   # so the export step finds it in this same window
  & $pandocExe --version | Select-Object -First 1
}
Step '5. Python + export tools (Python itself stays on C, ~250 MB)' {
  if (-not (Test-RealPython)) {
    if (Get-Command winget -ErrorAction SilentlyContinue) {
      winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
      $env:Path = [Environment]::GetEnvironmentVariable('Path','Machine') + ';' + [Environment]::GetEnvironmentVariable('Path','User')
    } else { throw 'Python missing and winget not available. Install Python 3.12 from python.org then run this setup again.' }
  }
  if (-not (Test-RealPython)) { throw 'Python still not found after install. Close this window, open a new PowerShell window, and run this setup again.' }
  python -m pip install --upgrade pip
  if ($LASTEXITCODE -ne 0) { throw 'pip upgrade failed' }
  python -m pip install openpyxl edge-tts uv
  if ($LASTEXITCODE -ne 0) { throw 'pip install failed' }
  $exp = Join-Path $InstallRoot 'export.py'
  Set-Content -Path $exp -Encoding UTF8 -Value $script:exportPy
}
Step '6. FastSD CPU (image generation on CPU, fully under the chosen folder)' {
  $d = $FastSdDir
  if (-not (Test-Path (Join-Path $d 'env\Scripts\python.exe'))) {
    $z = Join-Path $tmp 'fastsdcpu.zip'
    Get-File 'https://github.com/rupeshs/fastsdcpu/archive/refs/heads/main.zip' $z
    Expand-Archive -Path $z -DestinationPath $InstallRoot -Force
    Remove-Item $z -Force -ErrorAction SilentlyContinue
    # uv is needed on PATH for what follows; add the Python Scripts folder for this session.
    $scripts = (python -c "import sysconfig; print(sysconfig.get_path('scripts'))") | Select-Object -Last 1
    if ($scripts -and (Test-Path $scripts)) { $env:Path = "$scripts;$env:Path" }
    if ($NonInteractive) {
      # Same commands install.bat runs, but without its end-of-install pause (automated test mode).
      uv venv --python 3.11.6 "$d\env"
      if ($LASTEXITCODE -ne 0) { throw 'uv venv failed' }
      uv pip install --python "$d\env\Scripts\python.exe" torch==2.8.0 --index-url https://download.pytorch.org/whl/cpu
      if ($LASTEXITCODE -ne 0) { throw 'torch install failed' }
      uv pip install --python "$d\env\Scripts\python.exe" -r "$d\requirements.txt"
      if ($LASTEXITCODE -ne 0) { throw 'requirements install failed' }
    } else {
      Write-Host "Running FastSD CPU install.bat (can take a long time; press a key in its window when it pauses at the end)."
      Start-Process -FilePath (Join-Path $d 'install.bat') -WorkingDirectory $d -Wait
    }
  }
  if (-not (Test-Path (Join-Path $d 'env\Scripts\python.exe'))) { throw 'FastSD environment was not created. See the install window text for the error.' }
}
Write-Host ""; Write-Host "===== SUMMARY =====" -ForegroundColor Green
$results.GetEnumerator() | Sort-Object Name | ForEach-Object { Write-Host ("{0}  ->  {1}" -f $_.Name, $_.Value) }
Write-Host ""
Write-Host "Everything big is under $InstallRoot. On C remain only: Python, Edge, and small settings folders."
Write-Host "NOT automated (see the Arabic guide PDF, phases 4-5): Arabic voice (Edge TTS server, Arabic Whisper), VRM avatar, image editing."
Write-Host "Quick test: open PowerShell and run:  ollama run qwen3:8b"
Write-Host "Log saved: $log"
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
Stop-Transcript | Out-Null
if (-not $NonInteractive) { Read-Host "Press Enter to close" }
$fail = @($results.Values | Where-Object { $_ -ne 'OK' }).Count
exit $fail
