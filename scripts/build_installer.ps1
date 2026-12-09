$ErrorActionPreference = "Stop"

Write-Host "[1/5] Building OutlookWeb.exe (release)..." -ForegroundColor Cyan
cargo build --release --bin OutlookWeb
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "[2/5] Embedding multi-resolution Fluent 3D icon into OutlookWeb.exe..." -ForegroundColor Cyan
python "$PSScriptRoot\embed_icon.py" "target\release\OutlookWeb.exe" "assets\OutlookWeb.ico"
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "[3/5] Compressing installer payload (gzip)..." -ForegroundColor Cyan
$payloadDir = "target\installer_payload"
New-Item -ItemType Directory -Force $payloadDir | Out-Null
python -c @"
import gzip, shutil, os
os.makedirs(r'target\installer_payload', exist_ok=True)
for src, dst in [
    (r'target\release\OutlookWeb.exe', r'target\installer_payload\OutlookWeb.exe.gz'),
    (r'target\release\WebView2Loader.dll', r'target\installer_payload\WebView2Loader.dll.gz'),
]:
    with open(src, 'rb') as fin, gzip.open(dst, 'wb', compresslevel=9) as fout:
        shutil.copyfileobj(fin, fout)
    print(f'{src} -> {dst} ({os.path.getsize(dst):,} bytes)')
"@
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "[4/5] Building standalone 1-file OutlookWebSetup.exe..." -ForegroundColor Cyan
cargo build --release --features installer --bin OutlookWebSetup
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "[5/5] Embedding icon into OutlookWebSetup.exe and exporting to dist\..." -ForegroundColor Cyan
python "$PSScriptRoot\embed_icon.py" "target\release\OutlookWebSetup.exe" "assets\OutlookWeb.ico"
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

New-Item -ItemType Directory -Force "dist" | Out-Null
Copy-Item -Force "target\release\OutlookWebSetup.exe" "dist\OutlookWebSetup.exe"
$info = Get-Item "dist\OutlookWebSetup.exe"
Write-Host "`nBuild succeeded! Standalone installer ready:" -ForegroundColor Green
Write-Host "  $($info.FullName) ($([Math]::Round($info.Length / 1MB, 2)) MB)" -ForegroundColor Green
