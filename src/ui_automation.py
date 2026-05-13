from __future__ import annotations

import re
import time
from typing import Any, Dict, Optional
from src.utils import extract_sector_code, set_windows_clipboard_unicode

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

	@staticmethod
	def _normalize_selector(selector: Dict[str, Any]) -> Dict[str, Any]:
		"""Normaliza e filtra as chaves do seletor para o formato aceito pelo pywinauto.

		- aceita 'automation_id' e converte para 'auto_id'
		- remove chaves inválidas como 'backend', 'parent', 'top_level_only', etc.
		"""
		if not selector:
			return {}
		temp = dict(selector)
		if "automation_id" in temp and "auto_id" not in temp:
			temp["auto_id"] = temp.pop("automation_id")
		for invalid in ("backend", "parent", "top_level_only"):
			temp.pop(invalid, None)
		allowed_keys = {
			"title",
			"title_re",
			"control_type",
			"auto_id",
			"class_name",
			"best_match",
			"found_index",
		}
		return {k: v for k, v in temp.items() if k in allowed_keys}

	def _find_control(self, selector: Dict[str, Any]):
		if not self.window:
			raise UiNotReadyError("Janela do Nano não está pronta")
		norm = self._normalize_selector(selector)
		ctrl = self.window.child_window(**norm)
		return ctrl.wrapper_object()

	def _upgrade_to_type(self, ctrl, desired_type: str):
		"""Se o controle capturado for 'Static/Text', tenta achar o Edit/ComboBox irmão/pai."""
		try:
			fname = getattr(ctrl, "friendly_class_name", lambda: "")()
			if fname == desired_type:
				return ctrl
			if fname in {"Static", "Text"}:
				parent = None
				try:
					parent = ctrl.parent()
				except Exception:
					parent = None
				candidates = []
				if parent is not None:
					try:
						candidates = parent.descendants(control_type=desired_type)
					except Exception:
						candidates = []
				if candidates:
					return candidates[0]
				# fallback global (menos preciso)
				if self.window is not None:
					try:
						return self.window.child_window(control_type=desired_type).wrapper_object()
					except Exception:
						pass
		except Exception:
			pass
		return ctrl

	def _clear_and_type(self, selector: Dict[str, Any], text: str) -> None:
		ctrl = self._find_control(selector)
		ctrl = self._upgrade_to_type(ctrl, "Edit")
		s = str(text)
		try:
			ctrl.set_focus()
			if hasattr(ctrl, "set_edit_text"):
				try:
					ctrl.set_edit_text(s)
					return
				except Exception:
					pass
			ctrl.type_keys("^a{BACKSPACE}", set_foreground=True)
			if s:
				set_windows_clipboard_unicode(s)
				ctrl.type_keys("^v", set_foreground=True)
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
		ctrl = self._upgrade_to_type(ctrl, "ComboBox")
		s = str(text)
		try:
			ctrl.set_focus()
			try:
				edits = ctrl.descendants(control_type="Edit")
				if edits and hasattr(edits[0], "set_edit_text"):
					edits[0].set_edit_text(s)
					ctrl.type_keys("{ENTER}", set_foreground=True)
					return
			except Exception:
				pass
			ctrl.type_keys("^a{BACKSPACE}", set_foreground=True)
			if s:
				set_windows_clipboard_unicode(s)
				ctrl.type_keys("^v", set_foreground=True)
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

		# Descrição (anexa " = {grupo}" quando houver)
		descricao = str(item.get("descricao", "")).strip()
		grupo_txt = str(item.get("grupo", "")).strip()
		if descricao:
			final_desc = f"{descricao} = {grupo_txt}" if grupo_txt else descricao
			self._clear_and_type(fields.get("descricao", {}), final_desc)

		# Setor: extrai as 3 primeiras letras do componente textual (ex.: "09/10/25 IMPERADOR" -> "IMP")
		setor_code = extract_sector_code(item.get("setor"), letters=3)
		if setor_code:
			self._select_combobox_text(fields.get("setor", {}), setor_code)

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

		# Valores - força 2 casas e vírgula como separador
		custo = item.get("custo")
		venda = item.get("venda")

		if custo is not None:
			custo_str = (f"{float(custo):.2f}").replace(".", ",")
			self._clear_and_type(fields.get("custo", {}), custo_str)

		# Preço de venda: usar 1,00 como padrão quando vazio/None
		venda_val = venda if venda is not None else 1.0
		venda_str = (f"{float(venda_val):.2f}").replace(".", ",")
		self._clear_and_type(fields.get("venda", {}), venda_str)

		# Quantidade e "+ Adicionar"
		qtd = item.get("quantidade")
		if isinstance(qtd, int) and qtd > 0:
			self._clear_and_type(fields.get("quantidade", {}), str(qtd))
			self._click(buttons.get("adicionar_quantidade", {}))

		# Salvar e aguardar a tela limpar; confirmar modal com ENTER
		self._click(buttons.get("salvar", {}))
		time.sleep(0.7)
		try:
			self.window.type_keys("{ENTER}", set_foreground=True)
		except Exception:
			pass
