Param(
    [string]$Extractor = "newindia",
    [int]$Port = 8501,
    [int]$TimeoutSec = 60
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location $scriptDir

switch ($Extractor.ToLower()) {
    "newindia" { $scriptPath = "extractors\newindia_extractor.py" }
    "aicofindia" { $scriptPath = "extractors\aicofindia_extractor.py" }
    Default {
        Write-Error "Unknown extractor: $Extractor"
        exit 2
    }
}

function Test-Port([int]$p) {
    try {
        $tcp = New-Object System.Net.Sockets.TcpClient
        $async = $tcp.BeginConnect('127.0.0.1', $p, $null, $null)
        $wait = $async.AsyncWaitHandle.WaitOne(200)
        if ($wait -and $tcp.Connected) { $tcp.EndConnect($async); $tcp.Close(); return $true }
        else { $tcp.Close(); return $false }
    } catch { return $false }
}

# Find an available port (try up to +10)
$maxTries = 10
$tries = 0
while (Test-Port -p $Port -and $tries -lt $maxTries) {
    $Port += 1
    $tries += 1
}

if (Test-Port -p $Port) {
    Write-Error "No available port found in range. Last tried: $Port"
    exit 3
}

$logFile = Join-Path $scriptDir "streamlit_$Extractor.log"
if (Test-Path $logFile) { Remove-Item $logFile -Force }

$streamlitArgs = @('run', "$scriptPath", '--server.port', "$Port", '--server.headless', 'true', '--logger.level', 'info')

Write-Host "Starting Streamlit for '$Extractor' on port $Port (logs: $logFile)"

# Start Streamlit in a new hidden window, redirecting output to a log file
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = 'streamlit'
$psi.Arguments = $streamlitArgs -join ' '
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.UseShellExecute = $false
$psi.CreateNoWindow = $true

$proc = New-Object System.Diagnostics.Process
$proc.StartInfo = $psi
$proc.Start() | Out-Null

# Asynchronously copy output to log file
$stdOut = $proc.StandardOutput
$stdErr = $proc.StandardError
Start-Job -ScriptBlock {
    param($o,$e,$log)
    while (-not $o.EndOfStream -or -not $e.EndOfStream) {
        if (-not $o.EndOfStream) { $line = $o.ReadLine(); Add-Content -Path $log -Value $line }
        if (-not $e.EndOfStream) { $line = $e.ReadLine(); Add-Content -Path $log -Value $line }
        Start-Sleep -Milliseconds 100
    }
} -ArgumentList ($stdOut,$stdErr,$logFile) | Out-Null

# Wait until the server responds
$endTime = (Get-Date).AddSeconds($TimeoutSec)
$up = $false
while ((Get-Date) -lt $endTime) {
    try {
        $r = Invoke-WebRequest -Uri "http://localhost:$Port" -UseBasicParsing -TimeoutSec 3 -ErrorAction Stop
        if ($r.StatusCode -eq 200) { $up = $true; break }
    } catch {
        # not up yet
    }
    Start-Sleep -Seconds 1
}

if (-not $up) {
    Write-Error "Streamlit did not start within $TimeoutSec seconds. See log: $logFile"
    if (Test-Path $logFile) { Get-Content $logFile -Tail 50 }
    exit 4
}

Write-Host "Streamlit is up at http://localhost:$Port - opening browser"
Start-Process "http://localhost:$Port"

# Detach and return
exit 0
