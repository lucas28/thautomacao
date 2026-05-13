# Garantir cwd na raiz do projeto (evita falha ao rodar: powershell -File .\build_exe.ps1)
Set-Location $PSScriptRoot

# Ativar venv (prioriza Python 3.11)
if (Test-Path .\.venv311\Scripts\Activate.ps1) {
  & .\.venv311\Scripts\Activate.ps1
}
elseif (Test-Path .\.venv\Scripts\Activate.ps1) {
  & .\.venv\Scripts\Activate.ps1
}

# Limpar builds anteriores
Remove-Item -Recurse -Force dist, build -ErrorAction SilentlyContinue

# Flags de hidden-import (explicitas)
$hiddenFlags = "--hidden-import", "pyautogui", `
               "--hidden-import", "pyscreeze", `
               "--hidden-import", "pygetwindow", `
               "--hidden-import", "pymsgbox", `
               "--hidden-import", "mouseinfo", `
               "--hidden-import", "pyrect", `
               "--hidden-import", "pyperclip", `
               "--hidden-import", "pytweening"

# Gerar .exe CLI
pyinstaller --noconfirm `
  --onefile `
  --name nano-importador `
  --add-data "config.yaml;." `
  --add-data "README.md;." `
  $hiddenFlags `
  run.py

# Gerar .exe GUI
pyinstaller --noconfirm `
  --onefile `
  --name nano-importador-gui `
  --windowed `
  --add-data "config.yaml;." `
  --add-data "README.md;." `
  $hiddenFlags `
  src\gui_main.py

Write-Host "Executáveis gerados em .\dist: nano-importador.exe (CLI) e nano-importador-gui.exe (GUI)"

