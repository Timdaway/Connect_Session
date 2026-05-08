# build.ps1
# ---------
# Rebuild ConnectSessionTool.exe using the existing ConnectSessionTool.spec.
#
# Usage (run from project root in a non-admin PowerShell):
#   .\build.ps1
#
# Output:  dist\ConnectSessionTool.exe   (~13 MB, single-file, no console)
#
# Proxy : Intel corporate proxy is set for all pip operations so that
#         dependencies can be installed/upgraded behind the firewall.
#         Proxy : http://proxy-dmz.intel.com:912

$PYTHON = "C:\Users\timdaway\AppData\Local\Python\pythoncore-3.14-64\python.exe"
$SPEC   = Join-Path $PSScriptRoot "ConnectSessionTool.spec"
$PROXY  = "http://proxy-dmz.intel.com:912"

# Ensure PyInstaller is installed (uses proxy if it needs to download).
Write-Host "Checking / installing PyInstaller ..." -ForegroundColor Cyan
& $PYTHON -m pip install --quiet --proxy $PROXY pyinstaller

Write-Host "Building ConnectSessionTool.exe ..." -ForegroundColor Cyan
& $PYTHON -m PyInstaller $SPEC --clean 2>&1

if ($LASTEXITCODE -eq 0) {
    $exe = Join-Path $PSScriptRoot "dist\ConnectSessionTool.exe"
    $mb  = [math]::Round((Get-Item $exe).Length / 1MB, 1)
    Write-Host ""
    Write-Host "[PASS] Build succeeded: $exe  ($mb MB)" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "[FAIL] Build failed - check output above." -ForegroundColor Red
    exit 1
}
