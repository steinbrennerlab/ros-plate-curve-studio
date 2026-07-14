$ErrorActionPreference = "Stop"
$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PreferredPython = "C:\Users\adams\micromamba\envs\myenv\python.exe"

if (Test-Path -LiteralPath $PreferredPython) {
    $Python = $PreferredPython
} else {
    $Python = "python"
}

Set-Location -LiteralPath $ProjectDir
Write-Host "Starting ROS Plate Curve Studio at http://127.0.0.1:8050"
& $Python app.py

