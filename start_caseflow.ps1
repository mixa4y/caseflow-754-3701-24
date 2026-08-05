[CmdletBinding()]
param(
    [int]$Port = 0,
    [switch]$NoBrowser,
    [switch]$OpenMap
)

$ErrorActionPreference = "Stop"
$caseRoot = (Resolve-Path -LiteralPath $PSScriptRoot).Path
$configPath = Join-Path $caseRoot ".caseflow\config.json"
if (-not (Test-Path -LiteralPath $configPath)) {
    throw "CaseFlow ще не встановлено. Запустіть install_caseflow.ps1."
}
$config = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($Port -le 0) { $Port = [int]$config.port }
$pythonPath = [string]$config.python_path
if (-not (Test-Path -LiteralPath $pythonPath)) {
    throw "Python не знайдено за збереженим шляхом: $pythonPath"
}
$serverScript = Join-Path $caseRoot ".caseflow\app\server.py"
if (-not (Test-Path -LiteralPath $serverScript)) {
    throw "Не знайдено сервер CaseFlow: $serverScript"
}

$url = if ($OpenMap) { "http://127.0.0.1:$Port/legal-case-map.html" } else { "http://127.0.0.1:$Port/" }
$statusUrl = "http://127.0.0.1:$Port/api/status"
$alreadyRunning = $false
$status = $null
try {
    $status = Invoke-RestMethod -Uri $statusUrl -TimeoutSec 1
    $reportedRoot = [System.IO.Path]::GetFullPath([string]$status.root)
    if (-not $status.server -or [string]$status.server.product -ne "CaseFlow" -or -not [string]::Equals($reportedRoot, $caseRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Порт $Port уже зайнятий іншим застосунком або іншою справою: $reportedRoot"
    }
    $alreadyRunning = $true
} catch {
    if ($_.Exception.Message -like "Порт * уже зайнятий*") { throw }
}
if (-not $alreadyRunning) {
    $startupLog = Join-Path $caseRoot ".caseflow\logs\startup.log"
    $errorLog = Join-Path $caseRoot ".caseflow\logs\startup-error.log"
    $arguments = @("`"$serverScript`"", "--root", "`"$caseRoot`"", "--host", "127.0.0.1", "--port", [string]$Port)
    # Some managed shells inject both Path and PATH. Windows PowerShell's
    # Start-Process rejects that duplicate environment key, so normalize it.
    $processPath = [Environment]::GetEnvironmentVariable("Path", "Process")
    [Environment]::SetEnvironmentVariable("PATH", $null, "Process")
    [Environment]::SetEnvironmentVariable("Path", $processPath, "Process")
    $process = Start-Process -FilePath $pythonPath -ArgumentList $arguments -WorkingDirectory $caseRoot -WindowStyle Hidden -RedirectStandardOutput $startupLog -RedirectStandardError $errorLog -PassThru
    Set-Content -LiteralPath (Join-Path $caseRoot ".caseflow\server.pid") -Value $process.Id -Encoding ASCII
    $ready = $false
    for ($attempt = 0; $attempt -lt 40; $attempt++) {
        Start-Sleep -Milliseconds 200
        try {
            $status = Invoke-RestMethod -Uri $statusUrl -TimeoutSec 1
            $reportedRoot = [System.IO.Path]::GetFullPath([string]$status.root)
            if (-not $status.server -or [string]$status.server.product -ne "CaseFlow" -or -not [string]::Equals($reportedRoot, $caseRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "Порт $Port відповідає іншою справою: $reportedRoot"
            }
            $ready = $true
            break
        } catch {}
        if ($process.HasExited) { break }
    }
    if (-not $ready) {
        $tail = if (Test-Path -LiteralPath $errorLog) { (Get-Content -LiteralPath $errorLog -Tail 12 -ErrorAction SilentlyContinue) -join "`n" } else { "" }
        throw "Сервер CaseFlow не запустився на порту $Port. Перевірте .caseflow\logs\startup-error.log.`n$tail"
    }
}
Write-Host "CaseFlow: $url" -ForegroundColor Cyan
if (-not $NoBrowser) {
    Start-Process $url
}
