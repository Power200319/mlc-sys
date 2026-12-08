$ErrorActionPreference = 'Stop'

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$BackendDirectory = Join-Path $ProjectRoot 'backend'
$Python = Join-Path $BackendDirectory '.venv\Scripts\python.exe'

if (-not (Test-Path $Python)) {
    py -3.12 -m venv (Join-Path $BackendDirectory '.venv')
    if ($LASTEXITCODE -ne 0) { throw 'Python 3.12 is required to build the backend.' }
}

& $Python -m pip install -r (Join-Path $BackendDirectory 'requirements-desktop.txt')
if ($LASTEXITCODE -ne 0) { throw 'Could not install backend desktop dependencies.' }

& $Python (Join-Path $BackendDirectory 'build_desktop.py')
if ($LASTEXITCODE -ne 0) { throw 'Could not build the Windows backend sidecar.' }

Push-Location (Join-Path $ProjectRoot 'frontend')
try {
    npm ci
    if ($LASTEXITCODE -ne 0) { throw 'Could not install frontend dependencies.' }
    npm run desktop:package
    if ($LASTEXITCODE -ne 0) { throw 'Could not build the Windows installer.' }
}
finally {
    Pop-Location
}

Write-Host "Installer created in $ProjectRoot\frontend\release"
