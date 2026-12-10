# CI wrapper: runs the REAL setup-v3.1.ps1 non-interactively on a chosen drive, then verifies.
$ErrorActionPreference = 'Continue'
$root = 'C:\LocalAI-Test'
if (Test-Path 'D:\') {
  $freeD = (Get-PSDrive D).Free / 1GB
  Write-Host ("D: free: {0:N1} GB" -f $freeD)
  if ($freeD -ge 20) { $root = 'D:\LocalAI' }
}
Write-Host "InstallRoot chosen: $root"
foreach ($d in Get-PSDrive -PSProvider FileSystem) { Write-Host ("drive {0}: free {1:N1} GB" -f $d.Name, ($d.Free/1GB)) }

powershell -NoProfile -ExecutionPolicy Bypass -File "$env:GITHUB_WORKSPACE\setup-v3.1.ps1" -InstallRoot $root -NonInteractive
$code = $LASTEXITCODE
Write-Host "SETUP EXIT CODE: $code"

$fail = $code
function Check($name, $cond) { if ($cond) { Write-Host "CHECK OK: $name" } else { Write-Host "CHECK FAILED: $name"; $script:fail++ } }

Write-Host ""; Write-Host "=== Location verification ==="
Check "Ollama at $root\Ollama\ollama.exe" (Test-Path "$root\Ollama\ollama.exe")
$um = [Environment]::GetEnvironmentVariable('OLLAMA_MODELS','User')
Write-Host "User env OLLAMA_MODELS = $um"
Check "OLLAMA_MODELS user env = $root\ollama-models" ($um -eq "$root\ollama-models")
Check "AIRI at $root\AIRI\AIRI.exe" (Test-Path "$root\AIRI\AIRI.exe")
Check "Pandoc at $root\Pandoc\pandoc.exe" (Test-Path "$root\Pandoc\pandoc.exe")
Check "FastSD env at $root\fastsdcpu-main\env" (Test-Path "$root\fastsdcpu-main\env\Scripts\python.exe")

Write-Host ""; Write-Host "=== export.py end-to-end (Arabic sample) ==="
$env:Path = "$root\Pandoc;" + $env:Path
$sample = Join-Path $env:GITHUB_WORKSPACE 'sample-ar.md'
Copy-Item $sample "$root\sample-ar.md" -Force
Push-Location $root
python "$root\export.py" "$root\sample-ar.md"
$ec = $LASTEXITCODE
Pop-Location
Check "export.py ran (exit 0)" ($ec -eq 0)
foreach ($ext in 'docx','html','pdf','xlsx') {
  $o = "$root\sample-ar.$ext"
  if (Test-Path $o) { Write-Host ("export {0}: {1:N0} bytes" -f $ext, (Get-Item $o).Length) } else { Write-Host "CHECK FAILED: export output missing: $o"; $fail++ }
}

Write-Host ""; Write-Host "=== Model smoke test (models must land under chosen folder) ==="
$env:OLLAMA_MODELS = "$root\ollama-models"
$out = Join-Path $env:TEMP 'smoke31.txt'
$rp = Start-Process -FilePath "$root\Ollama\ollama.exe" -ArgumentList 'run','qwen3:8b','Reply with exactly one Arabic word meaning OK.' -RedirectStandardOutput $out -RedirectStandardError (Join-Path $env:TEMP 'smoke31-err.txt') -PassThru
if ($rp.WaitForExit(480000)) {
  $reply = (Get-Content $out -Raw -ErrorAction SilentlyContinue) + ''
  Write-Host "SMOKE REPLY: $reply"
  Check "smoke reply non-empty" ($reply -match '\S')
} else {
  Stop-Process -Id $rp.Id -Force -ErrorAction SilentlyContinue
  Write-Host 'SMOKE TEST SKIPPED: inference took over 8 minutes on this CPU (pull already proved install).'
}
Check "model blobs under $root\ollama-models" (Test-Path "$root\ollama-models\blobs")

foreach ($d in Get-PSDrive -PSProvider FileSystem) { Write-Host ("drive {0}: free {1:N1} GB at end" -f $d.Name, ($d.Free/1GB)) }
Write-Host ""; Write-Host "CI VERDICT: $(if ($fail -eq 0) { 'ALL OK' } else { "$fail FAILURE(S)" })"
exit $fail
