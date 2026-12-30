$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$python = Join-Path $root '.venv\Scripts\python.exe'
if (-not (Test-Path $python)) {
    throw "Virtual environment not found: $python"
}

$env:PYTHONUTF8 = '1'
Push-Location $root
try {
    & $python 'tools\make_icon.py'

    & $python -m PyInstaller `
        --noconfirm `
        --clean `
        --onefile `
        --windowed `
        --name 'PDF2Word' `
        --icon (Join-Path $root 'app\assets\icon.ico') `
        --add-data "$(Join-Path $root 'app\assets');assets" `
        --paths (Join-Path $root 'app') `
        --collect-submodules 'pdf2docx' `
        --collect-data 'rapidocr' `
        --hidden-import 'rapidocr.inference_engine.onnxruntime' `
        --runtime-hook (Join-Path $root 'packaging\runtime_hook.py') `
        --version-file (Join-Path $root 'packaging\version_info.txt') `
        --distpath (Join-Path $root 'dist') `
        --workpath (Join-Path $root 'build') `
        --specpath (Join-Path $root 'build') `
        (Join-Path $root 'app\main.py')

    if (-not (Test-Path (Join-Path $root 'dist\PDF2Word.exe'))) {
        throw 'Build failed: dist\PDF2Word.exe not found'
    }
    Get-Item (Join-Path $root 'dist\PDF2Word.exe') | Select-Object FullName, Length, LastWriteTime | Format-List
}
finally {
    Pop-Location
}
