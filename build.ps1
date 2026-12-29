$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
$python = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
if (-not (Test-Path $python)) {
    python -m venv .venv
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
& $python -m pip install -r requirements-build.txt
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& $python generate_demo.py --ensure
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$assetFiles = @('assets/tableforge.ico', 'assets/checked.png', 'assets/unchecked.png', 'assets/chevron.png')
if ($assetFiles | Where-Object { -not (Test-Path -LiteralPath $_ -PathType Leaf) }) {
    & $python -c "from tableforge import create_app, write_icon_assets; a=create_app(); write_icon_assets('assets')"
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
& $python -m PyInstaller --noconfirm --clean --onefile --windowed --noupx --name TableForge --icon assets/tableforge.ico --add-data 'demo_data;demo_data' --add-data 'assets;assets' --version-file version_info.txt tableforge.py
exit $LASTEXITCODE
