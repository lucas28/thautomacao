# Ativar venv (opcional, ajuste se precisar)
if (Test-Path .\.venv\Scripts\Activate.ps1) { & .\.venv\Scripts\Activate.ps1 }

# Limpar builds anteriores
Remove-Item -Recurse -Force dist, build -ErrorAction SilentlyContinue

# Gerar .exe CLI
pyinstaller --noconfirm `
  --onefile `
  --name nano-importador `
  --add-data "config.yaml;." `
  --add-data "README.md;." `
  run.py

# Gerar .exe GUI
pyinstaller --noconfirm `
  --onefile `
  --name nano-importador-gui `
  --windowed `
  --add-data "config.yaml;." `
  --add-data "README.md;." `
  src\gui_main.py

Write-Host "Executáveis gerados em .\dist: nano-importador.exe (CLI) e nano-importador-gui.exe (GUI)"

