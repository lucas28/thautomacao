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


def get_base_dir() -> str:
	if getattr(sys, 'frozen', False):
		return os.path.dirname(sys.executable)
	return os.path.dirname(os.path.abspath(__file__))


def load_config(path: str) -> Dict[str, Any]:
	with open(path, 'r', encoding='utf-8') as f:
		return yaml.safe_load(f)


def save_config(path: str, data: Dict[str, Any]) -> None:
	with open(path, 'w', encoding='utf-8') as f:
		yaml.safe_dump(data, f, allow_unicode=True, sort_keys=False)


def suggest_selector_from_point() -> Dict[str, Any]:
	# Espera 1.2s para posicionar o mouse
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


class App(tk.Tk):
	def __init__(self) -> None:
		super().__init__()
		self.title("Nano - Importador de Produtos")
		self.geometry("720x520")

		self.base_dir = get_base_dir()
		self.config_path = os.path.join(self.base_dir, 'config.yaml')
		self.config_data = load_config(self.config_path)

		self.create_widgets()

	def create_widgets(self) -> None:
		p = ttk.Notebook(self)
		p.pack(fill=tk.BOTH, expand=True)

		self.tab_run = ttk.Frame(p)
		self.tab_selectors = ttk.Frame(p)
		p.add(self.tab_run, text="Executar")
		p.add(self.tab_selectors, text="Configurar seletores")

		# Tab Executar
		self._build_run_tab()
		# Tab Seletores
		self._build_selectors_tab()

	def _build_run_tab(self) -> None:
		frm = ttk.Frame(self.tab_run, padding=10)
		frm.pack(fill=tk.BOTH, expand=True)

		# Excel
		row = 0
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

		# Sheet
		row += 1
		ttk.Label(frm, text="Aba (Sheet)").grid(row=row, column=0, sticky=tk.W)
		self.var_sheet = tk.StringVar(value=self.config_data.get('excel', {}).get('sheet_name', ''))
		self.cbo_sheet = ttk.Combobox(frm, textvariable=self.var_sheet, values=[], width=40)
		self.cbo_sheet.grid(row=row, column=1, sticky=tk.W)

		# Linhas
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

		# Botões
		row += 1
		btns = ttk.Frame(frm)
		btns.grid(row=row, column=0, columnspan=3, pady=10, sticky=tk.W)
		self.btn_dry = ttk.Button(btns, text="Simular (dry-run)", command=lambda: self._run(False))
		self.btn_go = ttk.Button(btns, text="Cadastrar (rodar)", command=lambda: self._run(True))
		self.btn_dry.pack(side=tk.LEFT, padx=4)
		self.btn_go.pack(side=tk.LEFT, padx=4)

		# Log
		row += 1
		ttk.Label(frm, text="Log").grid(row=row, column=0, sticky=tk.W)
		self.txt_log = tk.Text(frm, height=15)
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
		# do_run True = cadastrar; False = dry-run
		excel_path = self.var_excel.get().strip()
		sheet = self.var_sheet.get().strip() or self.config_data.get('excel', {}).get('sheet_name')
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

			except UiNotReadyError as e:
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

		# Ações
		btns = ttk.Frame(frm)
		btns.grid(row=row, column=0, columnspan=3, pady=10, sticky=tk.W)
		def save_all():
			save_config(self.config_path, self.config_data)
			messagebox.showinfo("Config", "config.yaml salvo com sucesso")
		ttk.Button(btns, text="Salvar config.yaml", command=save_all).pack(side=tk.LEFT)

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
