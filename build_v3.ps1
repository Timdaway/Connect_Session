# build_v3.ps1
# ------------
# Build ConnectSessionToolV3.exe using ConnectSessionToolV3.spec.
#
# Usage (run from project root in any PowerShell – no elevation needed):
#   .\build_v3.ps1
#
# Output : dist\ConnectSessionToolV3.exe  (single-file, no console,
#          UAC manifest embedded – always launches as Administrator)
#
# Proxy : Intel corporate proxy for pip operations behind the firewall.
#         Proxy : http://proxy-dmz.intel.com:912

$PYTHON = "C:\Users\timdaway\AppData\Local\Python\pythoncore-3.14-64\python.exe"
$SPEC   = Join-Path $PSScriptRoot "ConnectSessionToolV3.spec"
$PROXY  = "http://proxy-dmz.intel.com:912"

# Ensure PyInstaller is installed (uses proxy if it needs to download).
Write-Host "Checking / installing PyInstaller ..." -ForegroundColor Cyan
& $PYTHON -m pip install --quiet --proxy $PROXY pyinstaller

Write-Host "Building ConnectSessionToolV3.exe ..." -ForegroundColor Cyan
& $PYTHON -m PyInstaller $SPEC --clean 2>&1

if ($LASTEXITCODE -eq 0) {
    $exe = Join-Path $PSScriptRoot "dist\ConnectSessionToolV3.exe"
    $mb  = [math]::Round((Get-Item $exe).Length / 1MB, 1)
    Write-Host ""
    Write-Host "[PASS] Build succeeded: $exe  ($mb MB)" -ForegroundColor Green
} else {
    Write-Host ""
    Write-Host "[FAIL] Build failed - check output above." -ForegroundColor Red
    exit 1
}
