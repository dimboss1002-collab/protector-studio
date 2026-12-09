# Start only the local FastAPI Kassa. Serialize launchers, keep the listener's ancestors.
$ErrorActionPreference = 'Stop'
$projectRoot = $PSScriptRoot
$kassaDir = Join-Path $projectRoot 'kassa_desktop'
$pythonExe = Join-Path $kassaDir '.venv\Scripts\python.exe'
$mutex = New-Object System.Threading.Mutex($false, 'Local\ProtectorStudioKassa8501')
$acquired = $false
try {
    try { $acquired = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $acquired = $true }
    if (-not $acquired) { Write-Host 'Another Kassa launcher is running.'; exit 0 }
    $listeners = @(Get-NetTCPConnection -LocalPort 8501 -State Listen -ErrorAction SilentlyContinue)
    $processes = @(Get-CimInstance Win32_Process)
    $keep = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach ($listener in $listeners) {
        $processNumber = [int]$listener.OwningProcess
        while ($processNumber -gt 0 -and $keep.Add($processNumber)) {
            $owner = $processes | Where-Object { $_.ProcessId -eq $processNumber } | Select-Object -First 1
            if (-not $owner) { break }
            $processNumber = [int]$owner.ParentProcessId
        }
    }
    # Only processes explicitly launched from this project's venv, serving this app/port.
    $stale = @($processes | Where-Object {
        $_.CommandLine -and $_.CommandLine.IndexOf($pythonExe, [StringComparison]::OrdinalIgnoreCase) -ge 0 -and
        $_.CommandLine -match '\s-m\s+uvicorn\s+app:app\s' -and
        $_.CommandLine -match '(?:^|\s)--port(?:\s+|=)(?:8501|"8501")(?=\s|$)' -and -not $keep.Contains([int]$_.ProcessId)
    })
    foreach ($process in $stale) {
        if (Get-Process -Id $process.ProcessId -ErrorAction SilentlyContinue) {
            Write-Host "Stopping stale Kassa process $($process.ProcessId)"
            Stop-Process -Id $process.ProcessId -Force -ErrorAction SilentlyContinue
        }
    }
    if ($listeners.Count -gt 0) {
        try {
            $response = Invoke-WebRequest 'http://127.0.0.1:8501/openapi.json' -UseBasicParsing -TimeoutSec 5
            $schema = $response.Content | ConvertFrom-Json
            if ($schema.info.title -ne 'PROTECTOR Kassa') { throw 'Different application' }
            Write-Host 'Kassa is already running: http://127.0.0.1:8501'
            Start-Process 'http://127.0.0.1:8501'
            exit 0
        } catch { throw 'Port 8501 is occupied by another or unresponsive service. No listener was stopped.' }
    }
    if (-not (Test-Path $pythonExe)) {
        & python -m venv (Join-Path $kassaDir '.venv')
        if ($LASTEXITCODE -ne 0) { throw 'Cannot create Kassa virtual environment' }
    }
    $ErrorActionPreference = 'Continue'
    & $pythonExe -c 'import fastapi,uvicorn,openpyxl,requests'
    $dependencyExit = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    if ($dependencyExit -ne 0) {
        & $pythonExe -m pip install -r (Join-Path $kassaDir 'requirements.txt')
        if ($LASTEXITCODE -ne 0) { throw 'Cannot install Kassa dependencies' }
    }
    $started = Start-Process -FilePath $pythonExe -ArgumentList '-m uvicorn app:app --host 127.0.0.1 --port 8501' -WorkingDirectory $kassaDir -PassThru -RedirectStandardOutput (Join-Path $kassaDir 'uvicorn.log') -RedirectStandardError (Join-Path $kassaDir 'uvicorn-error.log')
    $ready = $false
    for ($attempt = 0; $attempt -lt 30; $attempt++) {
        if ($started.HasExited) { throw 'Kassa exited; see kassa_desktop/uvicorn-error.log' }
        try {
            $response = Invoke-WebRequest 'http://127.0.0.1:8501/openapi.json' -UseBasicParsing -TimeoutSec 1
            if (($response.Content | ConvertFrom-Json).info.title -eq 'PROTECTOR Kassa') { $ready = $true; break }
        } catch { }
        Start-Sleep -Milliseconds 500
    }
    if (-not $ready) { throw 'Kassa did not become ready; see kassa_desktop/uvicorn-error.log' }
    Write-Host 'Kassa started: http://127.0.0.1:8501'
    Start-Process 'http://127.0.0.1:8501'
} catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
} finally {
    if ($acquired) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
}
