# One-time setup on Windows: a private virtual environment in .venv (never the system
# Python), the package in editable mode, and tool detection saved to the user config.
#   powershell -ExecutionPolicy Bypass -File bootstrap.ps1            # create .venv, install, setup, doctor
#   powershell -ExecutionPolicy Bypass -File bootstrap.ps1 -AddToPath # also add .venv\Scripts to the user PATH
# Choose the interpreter with -Python C:\Path\to\python.exe (3.11+ required).
param([string]$Python = "", [switch]$AddToPath)
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

if ($Python -eq "") {
    foreach ($c in @("py -3.13", "py -3.12", "py -3.11", "python")) {
        $parts = $c.Split(" ")
        try {
            & $parts[0] $parts[1..9] -c "import sys; sys.exit(sys.version_info < (3, 11))" 2>$null
            if ($LASTEXITCODE -eq 0) { $Python = $c; break }
        } catch {}
    }
}
if ($Python -eq "") { Write-Error "Python 3.11+ not found; install it or pass -Python C:\path\python.exe"; exit 1 }
Write-Host "base interpreter: $Python"

$parts = $Python.Split(" ")
if (-not (Test-Path .venv\Scripts\python.exe)) { & $parts[0] $parts[1..9] -m venv .venv }
& .venv\Scripts\python.exe -m pip install --quiet --upgrade pip
& .venv\Scripts\python.exe -m pip install --quiet -e ".[math]"
& .venv\Scripts\create-presentation.exe setup
if ($AddToPath) {
    $scripts = Join-Path $PSScriptRoot ".venv\Scripts"
    $user = [Environment]::GetEnvironmentVariable("Path", "User")
    if ($user -notlike "*$scripts*") {
        [Environment]::SetEnvironmentVariable("Path", "$user;$scripts", "User")
        Write-Host "added $scripts to the user PATH (open a new terminal)"
    }
}
& .venv\Scripts\create-presentation.exe doctor
Write-Host "`nDone. Build a deck with:  $PSScriptRoot\.venv\Scripts\create-presentation.exe build path\to\deck.py"
