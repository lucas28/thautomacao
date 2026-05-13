## Automação de cadastro de produtos no Nano (Windows)

Este projeto lê um arquivo Excel (XLSX) e cadastra/atualiza produtos na tela de "Cadastro de Produto" do sistema Nano via automação de interface (UI Automation) com Python.

### Visão geral
- Leitura do Excel com `openpyxl`.
- Normalização de valores em pt-BR (moeda com vírgula, campos numéricos).
- Automação de UI com `pywinauto` (backend UIA) usando seletores configuráveis em `config.yaml`.
- Executáveis (.exe) gerados com PyInstaller.

### Requisitos
- Windows 10/11.
- Recomendado: Python 3.11 x64 (evitar 3.13 por compat do comtypes/pywinauto).
- Acesso ao sistema Nano com a tela de "Cadastro de Produto".

### Instalação (opcional, para rodar via Python)
1. Instale Python 3.11 (x64) e o pip.
2. No PowerShell, na pasta do projeto:
```powershell
py -3.11 -m venv .venv311
.\.venv311\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

### Configuração de seletores (passo crucial)
1. Abra o utilitário Inspect.exe (Windows SDK). Ele mostra `AutomationId`, `Name`, `ControlType` dos controles.
2. Abra o Nano e a tela de "Cadastro de Produto".
3. Com o Inspect, identifique os controles e ajuste `config.yaml`.

### Build dos executáveis (.exe)
```powershell
# criar venv com Python 3.11 (se ainda não existir)
py -3.11 -m venv .venv311
.\.venv311\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
# garantir comtypes compatível
python -m pip install "comtypes==1.2.0" --force-reinstall
# gerar .exe CLI e GUI
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```
Saída em `dist\nano-importador.exe` (CLI) e `dist\nano-importador-gui.exe` (GUI).

### Uso (via executável GUI)
- Com o NANO aberto na tela de cadastro, rode `nano-importador-gui.exe`.
- Selecione o Excel, a aba (sheet), e o intervalo (`start-row`/`end-row`).
- Primeiro “Simular (dry-run)”, depois “Cadastrar (rodar)”.

### CLI (opcional)
```powershell
.\dist\nano-importador.exe --excel ".\Cadastro de produtos - 2025 - 6870 a diante.xlsx" --start-row 274 --end-row 300 --dry-run false
```

### Observações
- Ajuste os seletores com Inspect.exe no PC onde o NANO roda.
- Se o NANO estiver “como Administrador”, execute o .exe também como Administrador.
- Para distribuir, crie uma Release e anexe um ZIP contendo `nano-importador-gui.exe` + `config.yaml`.

### Boas práticas
- Teste primeiro em ambiente de homologação (se possível) ou com 1–2 itens.
- Ajuste os seletores até todas as interações funcionarem de forma estável.
- Evite mover/janela mudar de resolução durante a execução.

### Solução de problemas
- Se `pywinauto` não localizar um controle, aumente `timeout_seconds` no `config.yaml` e revise os critérios com o Inspect.
- Se o Nano não tiver `AutomationId` nos controles, use `title`/`title_re` e a hierarquia (o caminho é percorrido com `child_window(...)`).
- Como último recurso, ative o modo `fallback_tab_sequence` no `config.yaml`.

### Licença
Uso interno.
