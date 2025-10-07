from __future__ import annotations

import re
import time
from typing import Any, Dict, Optional

from tenacity import retry, retry_if_exception_type, stop_after_attempt, wait_exponential

try:
	from pywinauto import Application, timings
	from pywinauto.findwindows import ElementNotFoundError
except Exception:  # noqa: BLE001
	Application = None  # type: ignore
	timings = None  # type: ignore
	ElementNotFoundError = Exception  # type: ignore


class UiNotReadyError(RuntimeError):
	pass


class NanoUiAutomation:
	def __init__(self, config: Dict[str, Any]):
		self.config = config
		self.app = None
		self.window = None

	def ensure_app_ready(self) -> None:
		app_cfg = self.config.get("app", {})
		title_re = app_cfg.get("window_title_re", ".*")
		timeout_seconds = int(app_cfg.get("timeout_seconds", 20))
		auto_start = bool(app_cfg.get("auto_start", False))
		exe_path = app_cfg.get("exe_path")

		if Application is None:
			raise UiNotReadyError("pywinauto não está disponível no ambiente")

		if auto_start and exe_path:
			self.app = Application(backend="uia").start(cmd_line=exe_path)
		else:
			self.app = Application(backend="uia").connect(title_re=title_re, timeout=timeout_seconds)

		self.window = self.app.window(title_re=title_re)
		self.window.wait("visible enabled ready", timeout=timeout_seconds)

		# Tornar interações mais tolerantes
		if timings:
			timings.Timings.Slow()  # type: ignore[attr-defined]

	def _find_control(self, selector: Dict[str, Any]):
		if not self.window:
			raise UiNotReadyError("Janela do Nano não está pronta")
		ctrl = self.window.child_window(**selector)
		return ctrl.wrapper_object()

	def _clear_and_type(self, selector: Dict[str, Any], text: str) -> None:
		ctrl = self._find_control(selector)
		try:
			ctrl.set_focus()
			ctrl.type_keys("^a{BACKSPACE}", set_foreground=True)
			ctrl.type_keys(str(text), with_spaces=True, set_foreground=True)
		except Exception as exc:  # noqa: BLE001
			raise UiNotReadyError(f"Falha ao digitar no controle: {exc}")

	def _click(self, selector: Dict[str, Any]) -> None:
		ctrl = self._find_control(selector)
		try:
			ctrl.click_input()
		except Exception as exc:  # noqa: BLE001
			raise UiNotReadyError(f"Falha ao clicar no controle: {exc}")

	def _set_checkbox(self, selector: Dict[str, Any], checked: bool = True) -> None:
		ctrl = self._find_control(selector)
		try:
			current = getattr(ctrl, "get_toggle_state", lambda: None)()
			# states: 0=Off, 1=On
			if current is None or (checked and current == 0) or ((not checked) and current == 1):
				ctrl.click_input()
		except Exception as exc:  # noqa: BLE001
			raise UiNotReadyError(f"Falha ao marcar checkbox: {exc}")

	def _select_combobox_text(self, selector: Dict[str, Any], text: str) -> None:
		ctrl = self._find_control(selector)
		try:
			ctrl.set_focus()
			# Muitas combos aceitam digitar o texto e ENTER
			ctrl.type_keys("^a{BACKSPACE}", set_foreground=True)
			ctrl.type_keys(str(text), with_spaces=True, set_foreground=True)
			ctrl.type_keys("{ENTER}", set_foreground=True)
		except Exception as exc:  # noqa: BLE001
			raise UiNotReadyError(f"Falha ao selecionar no ComboBox: {exc}")

	@retry(reraise=True, stop=stop_after_attempt(3), wait=wait_exponential(multiplier=0.8, min=1, max=5),
		   retry=retry_if_exception_type(UiNotReadyError))
	def create_or_update_product(self, item: Dict[str, Any]) -> None:
		selectors = self.config.get("selectors", {})
		fields = selectors.get("fields", {})
		buttons = selectors.get("buttons", {})

		# Código (checkbox para habilitar, depois preencher)
		codigo = str(item.get("id", "")).strip()
		if codigo:
			if fields.get("codigo_checkbox"):
				self._set_checkbox(fields.get("codigo_checkbox"), True)
			self._clear_and_type(fields.get("codigo", {}), codigo)

		# Descrição
		descricao = str(item.get("descricao", ""))
		if descricao:
			self._clear_and_type(fields.get("descricao", {}), descricao)

		# Setor (texto extraído de "data e banho")
		setor = str(item.get("setor", "")).split(" ")[0].strip() if item.get("setor") else ""
		if setor:
			self._select_combobox_text(fields.get("setor", {}), setor)

		# Grupo
		grupo = str(item.get("grupo", ""))
		if grupo:
			self._select_combobox_text(fields.get("grupo", {}), grupo)

		# Fornecedor
		fornecedor = str(item.get("fornecedor", ""))
		if fornecedor:
			self._select_combobox_text(fields.get("fornecedor", {}), fornecedor)

		# Unidade de Medida = UN sempre
		self._select_combobox_text(fields.get("unidade_medida", {}), "UN")

		# Valores
		custo = item.get("custo")
		venda = item.get("venda")
		if custo is not None:
			self._clear_and_type(fields.get("custo", {}), str(custo).replace(".", ","))
		if venda is not None:
			self._clear_and_type(fields.get("venda", {}), str(venda).replace(".", ","))

		# Quantidade e "+ Adicionar"
		qtd = item.get("quantidade")
		if isinstance(qtd, int) and qtd > 0:
			self._clear_and_type(fields.get("quantidade", {}), str(qtd))
			self._click(buttons.get("adicionar_quantidade", {}))

		# Salvar e aguardar a tela limpar
		self._click(buttons.get("salvar", {}))
		time.sleep(0.7)
