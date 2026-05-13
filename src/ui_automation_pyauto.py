from __future__ import annotations

import time
from typing import Any, Dict, Tuple

import pyautogui as pag

from src.utils import set_windows_clipboard_unicode

try:
	from pywinauto import Application
except Exception:  # noqa: BLE001
	Application = None  # type: ignore


class UiPyAutoError(RuntimeError):
	pass


class NanoUiAutomationPyAuto:
	def __init__(self, config: Dict[str, Any]):
		self.config = config
		self.win_rect: Tuple[int, int, int, int] | None = None  # (left, top, right, bottom)
		# Timings (configuráveis via config.yaml -> pyauto)
		pyauto_cfg = self.config.get("pyauto", {}) or {}
		self.pause_sec: float = float(pyauto_cfg.get("pause_sec", 1.0))
		self.type_interval: float = float(pyauto_cfg.get("type_interval_sec", 0.1))
		self.after_save_sec: float = float(pyauto_cfg.get("after_save_sleep_sec", 2.0))
		pag.FAILSAFE = True
		pag.PLEASE_DONT_USE_THIS_REALLY = False  # ensure default behavior
		pag.PAUSE = self.pause_sec

	def ensure_app_ready(self) -> None:
		app_cfg = self.config.get("app", {})
		title_re = app_cfg.get("window_title_re", ".*")
		if Application is None:
			raise UiPyAutoError("pywinauto ausente para localizar a janela do NANO")
		app = Application(backend="uia").connect(title_re=title_re, timeout=20)
		win = app.window(title_re=title_re)
		win.set_focus()
		rect = win.rectangle()
		self.win_rect = (rect.left, rect.top, rect.right, rect.bottom)

	def _abs_xy(self, key: str) -> Tuple[int, int]:
		pos_cfg = (self.config.get("pyauto", {}).get("positions", {}) or {}).get(key)
		if not pos_cfg:
			raise UiPyAutoError(f"Posição não configurada para '{key}' em config.yaml (pyauto.positions)")
		x_rel = int(pos_cfg.get("x", 0))
		y_rel = int(pos_cfg.get("y", 0))
		if not self.win_rect:
			raise UiPyAutoError("Janela do NANO não localizada")
		left, top, _, _ = self.win_rect
		return left + x_rel, top + y_rel

	def _click(self, key: str) -> None:
		x, y = self._abs_xy(key)
		pag.click(x, y)

	def _type(self, key: str, text: str, clear: bool = True) -> None:
		self._click(key)
		if clear:
			pag.hotkey("ctrl", "a")
			pag.press("backspace")
		t = str(text)
		if not t:
			return
		# typewrite só cobre ASCII; ç e demais acentos exigem colar do clipboard
		set_windows_clipboard_unicode(t)
		pag.hotkey("ctrl", "v")
		time.sleep(max(0.05, self.type_interval))

	def _select_dropdown(self, key: str, text: str) -> None:
		self._click(key)
		pag.hotkey("ctrl", "a")
		pag.press("backspace")
		t = str(text)
		if not t:
			pag.press("enter")
			return
		set_windows_clipboard_unicode(t)
		pag.hotkey("ctrl", "v")
		time.sleep(max(0.05, self.type_interval))
		pag.press("enter")

	def create_or_update_product(self, item: Dict[str, Any]) -> None:
		# Código (checkbox + campo)
		if item.get("id"):
			# checkbox pode ser opcional
			try:
				self._click("codigo_checkbox")
			except Exception:
				pass
			self._type("codigo", str(item.get("id")))

		desc = str(item.get("descricao") or "").strip()
		grupo_txt = str(item.get("grupo") or "").strip()
		if desc:
			final_desc = f"{desc} = {grupo_txt}" if grupo_txt else desc
			self._type("descricao", final_desc)

		from src.utils import extract_sector_code
		setor_code = extract_sector_code(item.get("setor"), letters=3)
		if setor_code:
			self._select_dropdown("setor", setor_code)

		if item.get("grupo"):
			self._select_dropdown("grupo", str(item.get("grupo")))

		if item.get("fornecedor"):
			self._select_dropdown("fornecedor", str(item.get("fornecedor")))

		# UN sempre
		self._select_dropdown("unidade_medida", "UN")

		if item.get("custo") is not None:
			custo_txt = (f"{float(item.get('custo')):.2f}").replace(".", ",")
			self._type("custo", custo_txt)
		venda_val = item.get("venda")
		if venda_val is None:
			venda_val = 1.0  # valor padrão quando não definido
		venda_txt = (f"{float(venda_val):.2f}").replace(".", ",")
		self._type("venda", venda_txt)

		qtd = item.get("quantidade")
		if isinstance(qtd, int) and qtd > 0:
			self._type("quantidade", str(qtd))
			self._click("adicionar_quantidade")

		self._click("salvar")
		time.sleep(self.after_save_sec)
		# Confirmar modal de sucesso (OK) com Enter
		pag.press("enter")
