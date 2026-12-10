$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Net.Http
$scriptPath = Join-Path $env:GITHUB_WORKSPACE 'setup-v3.2.ps1'
$source = Get-Content -Raw $scriptPath
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw ($errors | Out-String) }
$names = @('Test-OllamaModelPresent','Invoke-OllamaPullWithProgress')
foreach ($name in $names) {
  $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
  if (-not $fn) { throw "Missing helper: $name" }
  Invoke-Expression $fn.Extent.Text
}
$port = 12587
$job = Start-Job -ArgumentList $port -ScriptBlock {
  param($port)
  $listener = [System.Net.HttpListener]::new()
  $listener.Prefixes.Add("http://127.0.0.1:$port/")
  $listener.Start()
  $postCount = 0
  try {
    while ($postCount -lt 3) {
      $ctx = $listener.GetContext()
      $ctx.Response.Headers.Add('Access-Control-Allow-Origin','*')
      if ($ctx.Request.HttpMethod -eq 'GET') {
        $data = [Text.Encoding]::UTF8.GetBytes('{"models":[{"name":"qwen3:8b"}]}')
        $ctx.Response.ContentType = 'application/json'; $ctx.Response.ContentLength64 = $data.Length
        $ctx.Response.OutputStream.Write($data,0,$data.Length); $ctx.Response.Close(); continue
      }
      $postCount++
      $ctx.Response.ContentType = 'application/x-ndjson'
      if ($postCount -eq 1) {
        $data = [Text.Encoding]::UTF8.GetBytes('{"status":"pulling layer","total":1000000,"completed":250000}' + "`n")
        $ctx.Response.OutputStream.Write($data,0,$data.Length); $ctx.Response.Close()
      } else {
        foreach ($line in @('{"status":"pulling layer","total":1000000,"completed":500000}','{"status":"pulling layer","total":1000000,"completed":1000000}','{"status":"success"}')) {
          $data = [Text.Encoding]::UTF8.GetBytes($line + "`n")
          $ctx.Response.OutputStream.Write($data,0,$data.Length); $ctx.Response.OutputStream.Flush()
        }
        $ctx.Response.Close()
      }
    }
  } finally { $listener.Stop() }
}
try {
  $base = "http://127.0.0.1:$port"
  $deadline = (Get-Date).AddSeconds(20)
  do { Start-Sleep -Milliseconds 200; try { $null = Invoke-RestMethod "$base/api/tags" -TimeoutSec 1; $ready = $true } catch { $ready = $false } } while (-not $ready -and (Get-Date) -lt $deadline)
  if (-not $ready) { throw 'Mock Ollama server did not start.' }
  if (-not (Test-OllamaModelPresent 'qwen3:8b' $base)) { throw 'Model-present skip check failed.' }
  Write-Host 'MODEL-PRESENT SKIP CHECK OK'
  # Exercise pull as if the model were absent. The first stream is interrupted; the second succeeds.
  Invoke-OllamaPullWithProgress 'qwen3:8b' $base
  Write-Host 'STREAM + BYTE PROGRESS + RETRY TEST OK'
} finally { Stop-Job $job -ErrorAction SilentlyContinue; Remove-Job $job -Force -ErrorAction SilentlyContinue }
