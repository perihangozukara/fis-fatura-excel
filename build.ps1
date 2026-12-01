$ErrorActionPreference = 'Stop'
if (-not (Get-Command python -ErrorAction SilentlyContinue)) { throw 'Python bulunamadı.' }
python -m PyInstaller --noconfirm --clean --onefile --windowed --name FisFaturaExcel app.py
