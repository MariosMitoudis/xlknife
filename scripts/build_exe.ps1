# Builds dist\xlknife.exe: one file, OCR included, no Python needed on the target PC.
#   pip install -e ".[ocr,build]"
#   powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot)
# The project's .venv when there is one (a dev PC), else the Python on PATH (CI).
$python = if (Test-Path ".venv\Scripts\python.exe") { ".venv\Scripts\python.exe" } else { "python" }
New-Item -ItemType Directory -Force build | Out-Null

# RapidOCR fetches its default models on first use; run it once so they exist to be packed.
& $python -c "from xlknife.core.ocr import OcrEngine, OcrLanguage; [OcrEngine(l) for l in OcrLanguage]"
if ($LASTEXITCODE) { throw "OCR is not installed: pip install -e .[ocr,build]" }

# Windows wants an .ico for the exe; draw it from the app's SVG icon.
& $python -c @"
from PyQt6.QtGui import QGuiApplication, QImage, QPainter
from PyQt6.QtSvg import QSvgRenderer
from PIL import Image
app = QGuiApplication(['', '-platform', 'offscreen'])
image = QImage(256, 256, QImage.Format.Format_RGBA8888)
image.fill(0)
painter = QPainter(image)
QSvgRenderer('src/xlknife/ui/assets/icon.svg').render(painter)
painter.end()
bits = image.constBits()
bits.setsize(image.sizeInBytes())
Image.frombuffer('RGBA', (256, 256), bytes(bits), 'raw', 'RGBA', 0, 1).save(
    'build/xlknife.ico', sizes=[(16, 16), (32, 32), (48, 48), (256, 256)]
)
"@
if ($LASTEXITCODE) { throw "Could not draw the icon" }

& $python -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name xlknife `
    --icon build\xlknife.ico `
    --collect-data xlknife `
    --collect-all rapidocr `
    --paths src `
    scripts\xlknife_main.py
if ($LASTEXITCODE) { throw "PyInstaller failed" }

# Smoke test: the packed app must import and start (--version exits before any window).
$run = Start-Process dist\xlknife.exe -ArgumentList "--version" -Wait -PassThru
if ($run.ExitCode) { throw "dist\xlknife.exe failed to start (exit $($run.ExitCode))" }
Get-Item dist\xlknife.exe | Select-Object Name, @{n = "MB"; e = { [math]::Round($_.Length / 1MB) } }
