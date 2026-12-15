param([string]$Destinazione = 'dist', [string]$Python = '.venv\Scripts\python.exe')
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$python = (Resolve-Path $Python).Path
$bundle = Get-Item -LiteralPath 'cam_editor/excalidraw_assets/renderer.js' -ErrorAction SilentlyContinue
$rendererInputs = Get-ChildItem -LiteralPath 'renderer' -File
if (!$bundle -or ($rendererInputs | Where-Object LastWriteTimeUtc -gt $bundle.LastWriteTimeUtc)) {
    & npm.cmd ci --prefix renderer --no-audit --no-fund
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
    & node renderer/build.mjs
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
& $python -m PyInstaller --clean --noconfirm --windowed --onedir --name MDBind --distpath $Destinazione --add-data 'cam_editor/primi_passi.html:cam_editor' --add-data 'cam_editor/skills/mdbind-authoring/SKILL.md:cam_editor/skills/mdbind-authoring' --add-data 'cam_editor/excalidraw_assets:cam_editor/excalidraw_assets' --exclude-module PySide6.QtWebEngineCore --exclude-module PySide6.QtWebEngineWidgets launch_cam_editor.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

# Qt usa la libreria ICU di Windows. Quella raccolta da PyInstaller può
# esportare simboli con suffisso di versione incompatibili con Qt6Core.dll.
$internal = Join-Path (Resolve-Path -LiteralPath $Destinazione).Path 'MDBind\_internal'
Get-ChildItem -LiteralPath $internal -File |
    Where-Object { $_.Name -match '^(icuuc|icuin|icudt\d+)\.dll$' } |
    ForEach-Object { Remove-Item -LiteralPath $_.FullName }
