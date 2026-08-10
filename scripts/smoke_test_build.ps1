param(
    [int]$StartupSeconds = 5
)

$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$exePath = Join-Path $projectRoot "dist\FuelReport\FuelReport.exe"

if (-not (Test-Path -LiteralPath $exePath -PathType Leaf)) {
    throw "FuelReport.exe not found: $exePath"
}

$process = Start-Process -FilePath $exePath -PassThru
try {
    Start-Sleep -Seconds $StartupSeconds
    if ($process.HasExited) {
        throw "FuelReport.exe exited immediately with code $($process.ExitCode)"
    }
    $process.Refresh()
    if ($process.MainWindowHandle -eq 0) {
        throw "FuelReport.exe is running but no GUI window was detected"
    }
    Write-Host "PASS: FuelReport.exe opened a GUI window and remained running for $StartupSeconds seconds without an immediate crash."
}
finally {
    if (-not $process.HasExited) {
        Stop-Process -Id $process.Id -Force
    }
}
