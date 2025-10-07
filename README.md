## Automação de cadastro de produtos no Nano (Windows)

Este projeto lê um arquivo Excel (XLSX) e cadastra/atualiza produtos na tela de "Cadastro de Produto" do sistema Nano via automação de interface (UI Automation) com Python.

### Visão geral
- Leitura do Excel com `openpyxl`.
- Normalização de valores em pt-BR (moeda com vírgula, campos numéricos).
- Automação de UI com `pywinauto` (backend UIA) usando seletores configuráveis em `config.yaml`.
- Logs e checkpoint por linha para retomar processamento.

### Requisitos
- Windows 10/11.
- Python 3.10+ (para desenvolvimento e build). Para uso com .exe, não precisa de Python instalado.
- Acesso ao sistema Nano com a tela de "Cadastro de Produto".

### Instalação (opcional, para rodar via Python)
1. Instale o Python e o pip.
2. No PowerShell, na pasta do projeto:
```bash
python -m venv .venv
.\\.venv\\Scripts\\Activate.ps1
pip install -r requirements.txt
```

### Configuração de seletores (passo crucial)
1. Abra o utilitário Inspect.exe (Windows SDK). Ele mostra `AutomationId`, `Name`, `ControlType` dos controles.
2. Abra o Nano e a tela de "Cadastro de Produto".
3. Com o Inspect, identifique os controles e ajuste `config.yaml`.

### Uso (via Python)
- Processar a partir de uma linha:
```powershell
python -m src.main --excel ".\Cadastro de produtos - 2025 - 6870 a diante.xlsx" --start-row 274 --dry-run true
```
- Processar de uma linha a outra (inclusivo):
```powershell
python -m src.main --excel ".\Cadastro de produtos - 2025 - 6870 a diante.xlsx" --start-row 274 --end-row 300 --dry-run true
```

### Executável (.exe)
- Para gerar o .exe (no seu PC ou no PC da loja):
```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
python -m pip install -r requirements.txt
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```
- O arquivo final estará em `dist\nano-importador.exe`.
- Coloque o `config.yaml` ao lado do `.exe` (o script de build já embute um default, mas você pode sobrescrever colocando outro `config.yaml` junto do `.exe`).

#### Como usar o .exe
```powershell
# Exemplo (dry-run)
.\dist\nano-importador.exe --excel ".\Cadastro de produtos - 2025 - 6870 a diante.xlsx" --start-row 274 --end-row 300 --dry-run true

# Para cadastrar de verdade (NANO aberto na tela de cadastro):
.\dist\nano-importador.exe --excel ".\Cadastro de produtos - 2025 - 6870 a diante.xlsx" --start-row 274 --end-row 300 --dry-run false
```

Opções principais:
- `--excel`: caminho do XLSX.
- `--sheet`: nome da planilha (padrão vem do `config.yaml`).
- `--start-row`: começa a partir desta linha (1-index, cabeçalho = 1; padrão 2).
- `--end-row`: linha final inclusiva (0 = até o fim).
- `--limit`: processa no máximo N linhas (se `--end-row` não for usado).
- `--dry-run`: se true, apenas simula sem clicar/salvar.

Saída:
- Relatório CSV por linha em `run_logs\import_log.csv`.

### Observações
- Ajuste os seletores com Inspect.exe no PC onde o NANO roda.
- Execute com a janela do NANO visível e sem mexer o mouse/teclado durante o processo.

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
