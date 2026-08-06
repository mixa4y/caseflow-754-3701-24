[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$TargetPath = $PSScriptRoot,
    [string]$CaseNumber = "",
    [int]$Port = 8768,
    [string]$SevenZipPath = "",
    [switch]$Start
)

$ErrorActionPreference = "Stop"
$caseflowVersion = "1.3.0"
$sourceRoot = (Resolve-Path -LiteralPath $PSScriptRoot).Path
if (-not (Test-Path -LiteralPath $TargetPath)) {
    New-Item -ItemType Directory -Path $TargetPath -Force | Out-Null
}
$targetRoot = (Resolve-Path -LiteralPath $TargetPath).Path

function Copy-CaseFlowFile {
    param([string]$Source, [string]$Destination)
    $sourceFull = [System.IO.Path]::GetFullPath($Source)
    $destinationFull = [System.IO.Path]::GetFullPath($Destination)
    if ([string]::Equals($sourceFull, $destinationFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        return
    }
    Copy-Item -LiteralPath $sourceFull -Destination $destinationFull -Force
}

if ([string]::IsNullOrWhiteSpace($CaseNumber)) {
    $CaseNumber = Split-Path -Leaf $targetRoot
}

$folders = @(
    "00_INBOX",
    "01_ОПРАЦЬОВАНО",
    "02_РОЗПАКОВАНО",
    "03_РЕЄСТР",
    "03_РЕЄСТР\exports",
    "03_РЕЄСТР\manifests",
    "99_ПОТРЕБУЄ_ПЕРЕВІРКИ",
    "scripts",
    "tmp\caseflow_runs",
    "tmp\caseflow_anomalies\runs",
    "tmp\processing_queue",
    "tmp\summary_agent",
    ".caseflow\app\static",
    ".caseflow\logs",
    ".caseflow\secrets"
)
foreach ($relative in $folders) {
    New-Item -ItemType Directory -Path (Join-Path $targetRoot $relative) -Force | Out-Null
}

$sourceApp = Join-Path $sourceRoot "caseflow"
if (-not (Test-Path -LiteralPath (Join-Path $sourceApp "server.py"))) {
    $installedApp = Join-Path $sourceRoot ".caseflow\app"
    if (Test-Path -LiteralPath (Join-Path $installedApp "server.py")) {
        $sourceApp = $installedApp
    } else {
        throw "Не знайдено пакет CaseFlow: $sourceApp"
    }
}
Copy-CaseFlowFile (Join-Path $sourceApp "server.py") (Join-Path $targetRoot ".caseflow\app\server.py")
Copy-CaseFlowFile (Join-Path $sourceApp "caseflow_process.py") (Join-Path $targetRoot ".caseflow\app\caseflow_process.py")
Copy-CaseFlowFile (Join-Path $sourceApp "anomaly_detector.py") (Join-Path $targetRoot ".caseflow\app\anomaly_detector.py")
$sourceStatic = [System.IO.Path]::GetFullPath((Join-Path $sourceApp "static"))
$targetStatic = [System.IO.Path]::GetFullPath((Join-Path $targetRoot ".caseflow\app\static"))
if (-not [string]::Equals($sourceStatic, $targetStatic, [System.StringComparison]::OrdinalIgnoreCase)) {
    Copy-Item -Path (Join-Path $sourceStatic "*") -Destination $targetStatic -Recurse -Force
}
Copy-CaseFlowFile (Join-Path $sourceApp "caseflow_process.py") (Join-Path $targetRoot "scripts\caseflow_process.py")
Copy-CaseFlowFile (Join-Path $sourceApp "anomaly_detector.py") (Join-Path $targetRoot "scripts\anomaly_detector.py")

$sourceExecutable = Join-Path $sourceRoot "dist\CaseFlow.exe"
$installedExecutable = Join-Path $targetRoot "CaseFlow.exe"
$useExecutable = Test-Path -LiteralPath $sourceExecutable -PathType Leaf
if ($useExecutable) {
    Copy-CaseFlowFile $sourceExecutable $installedExecutable
}

$pythonCandidates = @()
if (-not [string]::IsNullOrWhiteSpace($env:CASEFLOW_PYTHON)) {
    $pythonCandidates += $env:CASEFLOW_PYTHON
}
$bundledPython = Join-Path $env:USERPROFILE ".cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if (Test-Path -LiteralPath $bundledPython) {
    $pythonCandidates += $bundledPython
}
$pythonCommand = Get-Command "python.exe" -ErrorAction SilentlyContinue
if ($pythonCommand) {
    $pythonCandidates += $pythonCommand.Source
}
$pyCommand = Get-Command "py.exe" -ErrorAction SilentlyContinue
if ($pyCommand) {
    try {
        $resolved = & $pyCommand.Source -3 -c "import sys; print(sys.executable)" 2>$null
        if ($LASTEXITCODE -eq 0 -and $resolved) {
            $pythonCandidates += $resolved.Trim()
        }
    } catch {}
}
$pythonPath = $pythonCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if (-not $pythonPath -and -not $useExecutable) {
    throw "Не знайдено Python 3. Встановіть Python або задайте CASEFLOW_PYTHON."
}

$sevenZipCandidates = @()
if (-not [string]::IsNullOrWhiteSpace($SevenZipPath)) { $sevenZipCandidates += $SevenZipPath }
if (-not [string]::IsNullOrWhiteSpace($env:CASEFLOW_7Z)) { $sevenZipCandidates += $env:CASEFLOW_7Z }
$sevenZipCandidates += @(
    (Join-Path $env:ProgramFiles "7-Zip\7z.exe"),
    "C:\Program Files\3uToolsV3\files\patchtools\7z-64\7z.exe",
    "C:\Program Files\3uToolsV3\files\patchtools\7z-32\7z.exe",
    "C:\Program Files\Lenovo\Lenovo Bootable Generator\7z.exe"
)
$sevenZipCommand = Get-Command "7z.exe" -ErrorAction SilentlyContinue
if ($sevenZipCommand) { $sevenZipCandidates += $sevenZipCommand.Source }
$resolvedSevenZip = $sevenZipCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1
if (-not $resolvedSevenZip) {
    throw "Не знайдено 7-Zip, необхідний для основного формату RAR. Встановіть 7-Zip або передайте -SevenZipPath."
}
$resolvedSevenZip = (Resolve-Path -LiteralPath $resolvedSevenZip).Path

$dependencyInfo = [pscustomobject]@{ python = $null; openpyxl = $null; pypdf = $null }
if ($pythonPath) {
    $dependencyCheck = & $pythonPath -c "import json,sys,openpyxl,pypdf; print(json.dumps({'python':sys.version.split()[0],'openpyxl':openpyxl.__version__,'pypdf':pypdf.__version__}))" 2>$null
    if ($LASTEXITCODE -ne 0 -and -not $useExecutable) {
        throw "У вибраному Python немає openpyxl або pypdf. Встановіть залежності або задайте CASEFLOW_PYTHON на сумісне середовище."
    }
    if ($LASTEXITCODE -eq 0) {
        $dependencyInfo = $dependencyCheck | ConvertFrom-Json
        $versionParts = ([string]$dependencyInfo.python).Split('.')
        $pythonMajor = [int]$versionParts[0]
        $pythonMinor = [int]$versionParts[1]
        if (($pythonMajor -ne 3 -or $pythonMinor -lt 10 -or $pythonMinor -gt 13) -and -not $useExecutable) {
            throw "Потрібен Python 3.10–3.13; знайдено $($dependencyInfo.python)."
        }
    }
}

$configPath = Join-Path $targetRoot ".caseflow\config.json"
$existingConfig = $null
if (Test-Path -LiteralPath $configPath) {
    try { $existingConfig = Get-Content -LiteralPath $configPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch {}
}
$googleClientId = if ($existingConfig -and $existingConfig.google) { [string]$existingConfig.google.client_id } else { "" }
$opacity = if ($existingConfig -and $existingConfig.ui -and $existingConfig.ui.panel_opacity) { [int]$existingConfig.ui.panel_opacity } else { 82 }
$config = [ordered]@{
    case_number = $CaseNumber
    python_path = if ($pythonPath) { $pythonPath } else { "" }
    seven_zip_path = $resolvedSevenZip
    port = $Port
    google = [ordered]@{ client_id = $googleClientId }
    ui = [ordered]@{ panel_opacity = $opacity }
}
$config | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $configPath -Encoding UTF8

$existingWorkbook = Get-ChildItem -LiteralPath (Join-Path $targetRoot "03_РЕЄСТР") -Filter "*.xlsx" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $existingWorkbook) {
    $template = Get-ChildItem -LiteralPath (Join-Path $sourceRoot "03_РЕЄСТР") -Filter "*.xlsx" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $template) {
        $template = Get-ChildItem -LiteralPath (Join-Path $sourceRoot "outputs\registry-legend-timeline-20260722") -Filter "*.xlsx" -File -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($template) {
        $safeCase = ($CaseNumber -replace '[<>:"/\\|?*]', '_')
        Copy-Item -LiteralPath $template.FullName -Destination (Join-Path $targetRoot "03_РЕЄСТР\Реєстр_$safeCase.xlsx") -Force
    }
}

$registerCandidates = @()
$registerCandidates += Get-ChildItem -LiteralPath (Join-Path $targetRoot "03_РЕЄСТР\exports") -Filter "*.xlsx" -File -ErrorAction SilentlyContinue
$registerCandidates += Get-ChildItem -LiteralPath (Join-Path $targetRoot "03_РЕЄСТР") -Filter "*.xlsx" -File -ErrorAction SilentlyContinue
$latestRegister = $registerCandidates | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if ($latestRegister) {
    Set-Content -LiteralPath (Join-Path $targetRoot "03_РЕЄСТР\ОСТАННІЙ_РЕЄСТР.txt") -Value $latestRegister.FullName -Encoding UTF8
}

$startScriptSource = Join-Path $sourceRoot "start_caseflow.ps1"
$stopScriptSource = Join-Path $sourceRoot "stop_caseflow.ps1"
Copy-CaseFlowFile $startScriptSource (Join-Path $targetRoot "start_caseflow.ps1")
Copy-CaseFlowFile $stopScriptSource (Join-Path $targetRoot "stop_caseflow.ps1")
foreach ($name in @("install_caseflow.ps1", "install_caseflow_wizard.ps1", "uninstall_caseflow.ps1", "CASEFLOW_README.md", "Встановити_CaseFlow.cmd")) {
    $source = Join-Path $sourceRoot $name
    if (Test-Path -LiteralPath $source) {
        Copy-CaseFlowFile $source (Join-Path $targetRoot $name)
    }
}

$mapSource = Join-Path $sourceRoot "legal-case-mind-map.html"
if (Test-Path -LiteralPath $mapSource) {
    Copy-CaseFlowFile $mapSource (Join-Path $targetRoot "legal-case-mind-map.html")
    Copy-CaseFlowFile $mapSource (Join-Path $targetRoot ".caseflow\app\static\legal-case-map.html")
}

$cmdContent = if ($useExecutable) {
    "@echo off`r`n`"%~dp0CaseFlow.exe`" --root `"%~dp0`" --port $Port`r`n"
} else {
    "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0start_caseflow.ps1`"`r`n"
}
Set-Content -LiteralPath (Join-Path $targetRoot "Відкрити_CaseFlow.cmd") -Value $cmdContent -Encoding ASCII
$mapCmdContent = if ($useExecutable) {
    "@echo off`r`nstart `"`" `"%~dp0legal-case-mind-map.html`"`r`n"
} else {
    "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0start_caseflow.ps1`" -OpenMap`r`n"
}
Set-Content -LiteralPath (Join-Path $targetRoot "Відкрити_Доказову_Мапу.cmd") -Value $mapCmdContent -Encoding ASCII

if (-not $useExecutable) {
    & $pythonPath -m py_compile (Join-Path $targetRoot ".caseflow\app\server.py") (Join-Path $targetRoot "scripts\caseflow_process.py") (Join-Path $targetRoot "scripts\anomaly_detector.py")
    if ($LASTEXITCODE -ne 0) {
        throw "Smoke test Python-скриптів не пройдено. Інсталяцію не фіналізовано."
    }
}

$installReport = [ordered]@{
    installed_at = (Get-Date).ToString("o")
    version = $caseflowVersion
    target = $targetRoot
    case_number = $CaseNumber
    port = $Port
    python = $pythonPath
    seven_zip = $resolvedSevenZip
    python_version = $dependencyInfo.python
    openpyxl = $dependencyInfo.openpyxl
    pypdf = $dependencyInfo.pypdf
    executable = if ($useExecutable) { $installedExecutable } else { $null }
    structure = $folders
}
$installReport | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $targetRoot ".caseflow\install.json") -Encoding UTF8

Write-Host "CaseFlow $caseflowVersion встановлено: $targetRoot" -ForegroundColor Green
Write-Host "Запуск: $(Join-Path $targetRoot 'Відкрити_CaseFlow.cmd')"
if ($Start) {
    if ($useExecutable) {
        Start-Process -FilePath $installedExecutable -ArgumentList @("--root", $targetRoot, "--port", "$Port")
    } else {
        & (Join-Path $targetRoot "start_caseflow.ps1") -Port $Port
    }
}
