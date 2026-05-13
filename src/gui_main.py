from __future__ import annotations

import os
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict

import yaml
from openpyxl import load_workbook
from pywinauto import Desktop
from win32api import GetCursorPos

from src.excel_reader import load_products_from_excel
from src.ui_automation import NanoUiAutomation, UiNotReadyError
from src.ui_automation_pyauto import NanoUiAutomationPyAuto, UiPyAutoError


DEFAULT_CONFIG: Dict[str, Any] = {
	"app": {
		"window_title_re": ".*Cadastro de Produto.*",
		"exe_path": "",
		"auto_start": False,
		"timeout_seconds": 20,
		"backend": "pyauto",
	},
	"excel": {
		"sheet_name": "CADASTRO DE PRODUTOS",
		"columns": {
			"id": "referência",
			"descricao": "descrição",
			"setor": "data e banho",
			"custo": "R$ custo",
			"venda": "R$ de venda",
			"grupo": "grupo",
			"fornecedor": "fornecedor",
			"quantidade": "quantidade",
		},
	},
	"selectors": {
		"fields": {
			"codigo_checkbox": {"title_re": '^Código$', "control_type": "CheckBox"},
			"codigo": {"title_re": '^Código$', "control_type": "Edit"},
			"descricao": {"automation_id": "txtDescricao", "control_type": "Edit"},
			"setor": {"title_re": '^Setor$', "control_type": "ComboBox"},
			"grupo": {"title_re": '^Grupo$', "control_type": "ComboBox"},
			"fornecedor": {"title_re": '^Fornecedor$', "control_type": "ComboBox"},
			"unidade_medida": {"title_re": '^Unid\\. Med\\.$', "control_type": "Edit"},
			"custo": {"title_re": '^Custo.*', "control_type": "Edit"},
			"venda": {"title_re": '^Venda.*', "control_type": "Edit"},
			"quantidade": {"title_re": '^Qtd$', "control_type": "Edit"},
		},
		"buttons": {
			"adicionar_quantidade": {"title_re": '^(?:\\+\\s*Adicionar|\\+)$', "control_type": "Button"},
			"salvar": {"title": "Salvar", "control_type": "Button"},
		},
	},
	"pyauto": {
		"pause_sec": 1.0,
		"type_interval_sec": 0.1,
		"after_save_sleep_sec": 2.0,
		"positions": {}
	},
}


def get_base_dir() -> str:
	if getattr(sys, 'frozen', False):
		return os.path.dirname(sys.executable)
	return os.path.dirname(os.path.abspath(__file__))


def load_config(path: str) -> Dict[str, Any]:
	try:
		with open(path, 'r', encoding='utf-8') as f:
			data = yaml.safe_load(f) or {}
	except FileNotFoundError:
		data = {}
	# Ensure we have a usable dict and inject defaults for missing sections
	if not isinstance(data, dict) or not data:
		data = DEFAULT_CONFIG.copy()
		# Persist a default file next to the executable for the user to edit
		try:
			with open(path, 'w', encoding='utf-8') as wf:
				yaml.safe_dump(data, wf, allow_unicode=True, sort_keys=False)
		except Exception:
			pass
	return data


def save_config(path: str, data: Dict[str, Any]) -> None:
	with open(path, 'w', encoding='utf-8') as f:
		yaml.safe_dump(data, f, allow_unicode=True, sort_keys=False)


def suggest_trSelector_from_point() -> Dict[str, Any]:
	# kept for backward compatibility if referenced elsewhere
	return {}


def suggest_selector_from_point() -> Dict[str, Any]:
	# Espera 1.2s para o usuário posicionar o mouse
	time.sleep(1.2)
	x, y = GetCursorPos()
	el = Desktop(backend="uia").from_point(x, y)
	name = el.window_text() or ""
	ctrl_type = getattr(el, 'friendly_class_name', lambda: '')() or ""
	auto_id = getattr(getattr(el, 'element_info', None), 'automation_id', '') if hasattr(el, 'element_info') else ''
	selector: Dict[str, Any] = {}
	if auto_id:
		selector['automation_id'] = auto_id
	elif name:
		selector['title'] = name
	if ctrl_type:
		selector['control_type'] = ctrl_type
	return selector


def get_nano_window_rect(title_re: str) -> tuple[int, int, int, int]:
	app = Desktop(backend="uia")
	win = app.window(title_re=title_re)
	rect = win.rectangle()
	return (rect.left, rect.top, rect.right, rect.bottom)


class App(tk.Tk):
	def __init__(self) -> None:
		super().__init__()
		self.title("Nano - Importador de Produtos")
		self.geometry("820x620")

		self.base_dir = get_base_dir()
		self.config_path = os.path.join(self.base_dir, 'config.yaml')
		self.config_data = load_config(self.config_path)

		self.create_widgets()

	def create_widgets(self) -> None:
		p = ttk.Notebook(self)
		p.pack(fill=tk.BOTH, expand=True)

		self.tab_run = ttk.Frame(p)
		self.tab_selectors = ttk.Frame(p)
		self.tab_positions = ttk.Frame(p)
		p.add(self.tab_run, text="Executar")
		p.add(self.tab_selectors, text="Configurar seletores (UIA)")
		p.add(self.tab_positions, text="Posições (mouse)")

		self._build_run_tab()
		self._build_selectors_tab()
		self._build_positions_tab()

	def _build_run_tab(self) -> None:
		frm = ttk.Frame(self.tab_run, padding=10)
		frm.pack(fill=tk.BOTH, expand=True)

		row = 0
		ttk.Label(frm, text="Backend").grid(row=row, column=0, sticky=tk.W)
		self.var_backend = tk.StringVar(value=self.config_data.get('app', {}).get('backend', 'pyauto'))
		cbo_backend = ttk.Combobox(frm, textvariable=self.var_backend, values=["pyauto", "uia"], width=10)
		cbo_backend.grid(row=row, column=1, sticky=tk.W)

		row += 1
		ttk.Label(frm, text="Arquivo Excel").grid(row=row, column=0, sticky=tk.W)
		self.var_excel = tk.StringVar()
		entry_excel = ttk.Entry(frm, textvariable=self.var_excel, width=70)
		entry_excel.grid(row=row, column=1, sticky=tk.W)
		def browse_excel():
			path = filedialog.askopenfilename(title="Selecione o Excel", filetypes=[("Excel", "*.xlsx")])
			if path:
				self.var_excel.set(path)
				self._try_load_sheets(path)
		ttk.Button(frm, text="Procurar...", command=browse_excel).grid(row=row, column=2, padx=6)

		row += 1
		ttk.Label(frm, text="Aba (Sheet)").grid(row=row, column=0, sticky=tk.W)
		self.var_sheet = tk.StringVar(value=self.config_data.get('excel', {}).get('sheet_name', ''))
		self.cbo_sheet = ttk.Combobox(frm, textvariable=self.var_sheet, values=[], width=40)
		self.cbo_sheet.grid(row=row, column=1, sticky=tk.W)

		row += 1
		ttk.Label(frm, text="Linha inicial (start)").grid(row=row, column=0, sticky=tk.W)
		self.var_start = tk.StringVar(value="2")
		entry_start = ttk.Entry(frm, textvariable=self.var_start, width=10)
		entry_start.grid(row=row, column=1, sticky=tk.W)

		row += 1
		ttk.Label(frm, text="Linha final (end) - 0 até o fim").grid(row=row, column=0, sticky=tk.W)
		self.var_end = tk.StringVar(value="0")
		entry_end = ttk.Entry(frm, textvariable=self.var_end, width=10)
		entry_end.grid(row=row, column=1, sticky=tk.W)

		row += 1
		btns = ttk.Frame(frm)
		btns.grid(row=row, column=0, columnspan=3, pady=10, sticky=tk.W)
		self.btn_dry = ttk.Button(btns, text="Simular (dry-run)", command=lambda: self._run(False))
		self.btn_go = ttk.Button(btns, text="Cadastrar (rodar)", command=lambda: self._run(True))
		self.btn_dry.pack(side=tk.LEFT, padx=4)
		self.btn_go.pack(side=tk.LEFT, padx=4)

		row += 1
		ttk.Label(frm, text="Log").grid(row=row, column=0, sticky=tk.W)
		self.txt_log = tk.Text(frm, height=18)
		self.txt_log.grid(row=row, column=1, columnspan=2, sticky=tk.NSEW)
		frm.rowconfigure(row, weight=1)
		frm.columnconfigure(1, weight=1)

	def _try_load_sheets(self, excel_path: str) -> None:
		try:
			wb = load_workbook(excel_path, read_only=True)
			self.cbo_sheet['values'] = wb.sheetnames
			if self.var_sheet.get() not in wb.sheetnames and wb.sheetnames:
				self.var_sheet.set(wb.sheetnames[0])
		except Exception as exc:
			messagebox.showerror("Erro", f"Falha ao ler abas do Excel: {exc}")

	def _append_log(self, text: str) -> None:
		self.txt_log.insert(tk.END, text + "\n")
		self.txt_log.see(tk.END)

	def _run(self, do_run: bool) -> None:
		excel_path = self.var_excel.get().strip()
		sheet = self.var_sheet.get().strip() or self.config_data.get('excel', {}).get('sheet_name')
		backend = self.var_backend.get().strip() or 'pyauto'
		try:
			start = int(self.var_start.get().strip() or '2')
			end = int(self.var_end.get().strip() or '0')
		except ValueError:
			messagebox.showerror("Erro", "Start/End devem ser números inteiros")
			return

		if not os.path.isfile(excel_path):
			messagebox.showerror("Erro", "Selecione um arquivo Excel válido")
			return

		def worker():
			from src.excel_reader import load_products_from_excel
			try:
				self.btn_dry.state(['disabled'])
				self.btn_go.state(['disabled'])
				self._append_log("Lendo planilha...")
				computed_limit = 0
				if end and end > 0:
					if end < start:
						raise ValueError("Linha final deve ser >= linha inicial")
					computed_limit = end - start + 1
				products = load_products_from_excel(
					excel_path=excel_path,
					sheet_name=sheet,
					column_mapping=self.config_data.get('excel', {}).get('columns', {}),
					start_row=start,
					limit=computed_limit,
				)
				self._append_log(f"Itens a processar: {len(products)}")

				if backend == 'pyauto':
					ui = NanoUiAutomationPyAuto(config=self.config_data)
				else:
					ui = NanoUiAutomation(config=self.config_data)

				if do_run:
					self._append_log("Conectando ao NANO...")
					ui.ensure_app_ready()

				for item in products:
					if do_run:
						ui.create_or_update_product(item)
						self._append_log(f"OK: {item.get('id')} - {item.get('descricao')}")
					else:
						self._append_log(f"[DRY-RUN] {item.get('id')} - {item.get('descricao')}")

			except (UiNotReadyError, UiPyAutoError) as e:
				messagebox.showerror("UI", str(e))
			except Exception as e:
				messagebox.showerror("Erro", str(e))
			finally:
				self.btn_dry.state(['!disabled'])
				self.btn_go.state(['!disabled'])

		threading.Thread(target=worker, daemon=True).start()

	def _build_selectors_tab(self) -> None:
		frm = ttk.Frame(self.tab_selectors, padding=10)
		frm.pack(fill=tk.BOTH, expand=True)

		self.selector_keys = [
			('fields.codigo_checkbox', 'Checkbox Código'),
			('fields.codigo', 'Campo Código'),
			('fields.descricao', 'Descrição'),
			('fields.setor', 'Setor (Combo)'),
			('fields.grupo', 'Grupo (Combo)'),
			('fields.fornecedor', 'Fornecedor (Combo)'),
			('fields.unidade_medida', 'Unidade Medida (Combo)'),
			('fields.custo', 'Custo R$'),
			('fields.venda', 'Venda R$'),
			('fields.quantidade', 'Quantidade'),
			('buttons.adicionar_quantidade', '+ Adicionar'),
			('buttons.salvar', 'Salvar'),
		]

		row = 0
		for key, label in self.selector_keys:
			ttk.Label(frm, text=label).grid(row=row, column=0, sticky=tk.W)
			var_preview = tk.StringVar(value=str(self._get_selector(key)))
			entry = ttk.Entry(frm, textvariable=var_preview, width=60)
			entry.grid(row=row, column=1, sticky=tk.W)
			def make_capture(k=key, v=var_preview):
				def _do():
					messagebox.showinfo("Captura", "Coloque o mouse sobre o controle no NANO. A captura ocorrerá em ~1 segundo.")
					selector = suggest_selector_from_point()
					self._set_selector(k, selector)
					v.set(str(selector))
				return _do
			btn = ttk.Button(frm, text="Capturar", command=make_capture())
			btn.grid(row=row, column=2, padx=6)
			row += 1

		btns = ttk.Frame(frm)
		btns.grid(row=row, column=0, columnspan=3, pady=10, sticky=tk.W)
		def save_all():
			save_config(self.config_path, self.config_data)
			messagebox.showinfo("Config", "config.yaml salvo com sucesso")
		ttk.Button(btns, text="Salvar config.yaml", command=save_all).pack(side=tk.LEFT)

	def _build_positions_tab(self) -> None:
		frm = ttk.Frame(self.tab_positions, padding=10)
		frm.pack(fill=tk.BOTH, expand=True)

		app_title_re = self.config_data.get('app', {}).get('window_title_re', '.*Cadastro de Produto.*')
		self.pos_keys = [
			('codigo_checkbox', 'Checkbox Código'),
			('codigo', 'Campo Código'),
			('descricao', 'Descrição'),
			('setor', 'Setor (Combo)'),
			('grupo', 'Grupo (Combo)'),
			('fornecedor', 'Fornecedor (Combo)'),
			('unidade_medida', 'Unidade Medida (Combo)'),
			('custo', 'Custo R$'),
			('venda', 'Venda R$'),
			('quantidade', 'Quantidade'),
			('adicionar_quantidade', '+ Adicionar'),
			('salvar', 'Salvar'),
		]

		def get_positions_dict() -> Dict[str, Any]:
			pyauto = self.config_data.setdefault('pyauto', {})
			positions = pyauto.get('positions')
			if not isinstance(positions, dict):
				positions = {}
				pyauto['positions'] = positions
			return positions

		row = 0
		for key, label in self.pos_keys:
			ttk.Label(frm, text=label).grid(row=row, column=0, sticky=tk.W)
			val = get_positions_dict().get(key, {})
			var_preview = tk.StringVar(value=str(val))
			entry = ttk.Entry(frm, textvariable=var_preview, width=40)
			entry.grid(row=row, column=1, sticky=tk.W)

			def make_capture(k=key, v=var_preview):
				def _do():
					messagebox.showinfo("Capturar posição", "Clique em OK, ALT+TAB para o NANO e pare o mouse sobre o campo por ~1s.")
					# localizar janela e calcular posição relativa
					left, top, right, bottom = get_nano_window_rect(app_title_re)
					time.sleep(1.2)
					x, y = GetCursorPos()
					rel = {"x": int(x - left), "y": int(y - top)}
					get_positions_dict()[k] = rel
					v.set(str(rel))
				return _do
			btn = ttk.Button(frm, text="Capturar posição", command=make_capture())
			btn.grid(row=row, column=2, padx=6)
			row += 1

		btns = ttk.Frame(frm)
		btns.grid(row=row, column=0, columnspan=3, pady=10, sticky=tk.W)
		def save_positions():
			save_config(self.config_path, self.config_data)
			messagebox.showinfo("Config", "Posições salvas no config.yaml")
		ttk.Button(btns, text="Salvar posições", command=save_positions).pack(side=tk.LEFT)

	def _get_selector(self, dotted_path: str) -> Dict[str, Any]:
		parts = dotted_path.split('.')
		node = self.config_data.get('selectors', {})
		for p in parts:
			node = node.get(p, {})
		return node or {}

	def _set_selector(self, dotted_path: str, value: Dict[str, Any]) -> None:
		parts = dotted_path.split('.')
		node = self.config_data.setdefault('selectors', {})
		for p in parts[:-1]:
			node = node.setdefault(p, {})
		node[parts[-1]] = value


def main() -> None:
	app = App()
	app.mainloop()


if __name__ == '__main__':
	main()
