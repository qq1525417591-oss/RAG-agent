$ErrorActionPreference = "Continue"
$jarPath = "D:\工作资料\agent-test\bootstrap\target\bootstrap-0.0.1-SNAPSHOT.jar"
$logFile = "D:\工作资料\agent-test\backend-new.log"

$process = Start-Process -FilePath "java" -ArgumentList "-jar", $jarPath -PassThru -NoNewWindow -RedirectStandardOutput $logFile -RedirectStandardError ($logFile -replace "\.log$", "-error.log")
Write-Host "Started backend with PID: $($process.Id)"

# Wait for startup
Start-Sleep -Seconds 25

# Check if still running
if (-not $process.HasExited) {
    Write-Host "Backend is running. PID: $($process.Id)"
} else {
    Write-Host "Backend exited with code: $($process.ExitCode)"
}
