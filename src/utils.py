from __future__ import annotations

import math
import os
import re
from typing import Optional
from decimal import Decimal, InvalidOperation

import win32clipboard
import win32con


def set_windows_clipboard_unicode(text: str) -> None:
	"""Grava texto no clipboard como Unicode (CF_UNICODETEXT).

	Usado para colar caracteres fora do ASCII (ex.: ç, ã) em apps Windows,
	já que simulação tecla a tecla costuma depender do layout US.
	"""
	win32clipboard.OpenClipboard()
	try:
		win32clipboard.EmptyClipboard()
		win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, str(text))
	finally:
		win32clipboard.CloseClipboard()


def ensure_directory(path: str) -> None:
	if not path:
		return
	os.makedirs(path, exist_ok=True)


def sanitize_string(value: object) -> str:
	text = str(value or "").strip()
	return text


def parse_brazilian_currency(value: object) -> Optional[float]:
	"""Converte entradas de moeda brasileiras/numéricas para float.

	Suporta valores como:
	- 50,00  -> 50.00
	- 1.234,56 -> 1234.56
	- 50      -> 50.00
	- 50.00   -> 50.00
	Ignora símbolo 'R$' e espaços. Retorna None se não conseguir interpretar.
	"""
	if value is None:
		return None
	# Se já for numérico (int/float/Decimal), apenas converte para float
	if isinstance(value, (int, float, Decimal)):
		try:
			return float(value)
		except Exception:
			return None

	text = str(value).strip()
	if not text:
		return None
	# remove símbolo de moeda e espaços
	text = text.replace("R$", "").replace(" ", "")
	# Se houver vírgula e ponto, assuma que ponto é separador de milhar e remova-os, mantendo vírgula como separador decimal
	if "," in text and "." in text:
		text = text.replace(".", "")
		text = text.replace(",", ".")
	else:
		# Se só houver vírgula, trate como separador decimal
		if "," in text and "." not in text:
			text = text.replace(",", ".")
	# Caso contrário, mantém como está (ex.: "50.00" ou "50")
	try:
		return float(text)
	except Exception:
		# Tenta extrair dígitos e um possível separador decimal
		m = re.search(r"-?\d+[\.,]?\d*", text)
		if m:
			return float(m.group(0).replace(",", "."))
		return None


def extract_sector_code(raw_value: object, letters: int = 3) -> str:
	"""Extrai as primeiras 'letters' letras do componente textual do setor.
	Ex.: "09/10/25 IMPERADOR" -> "IMP".
	Ignora datas/números e acentos são preservados na busca.
	"""
	text = sanitize_string(raw_value)
	if not text:
		return ""
	tokens = re.findall(r"[A-Za-zÀ-ÿ]+", text)
	if not tokens:
		return ""
	# Em formatos com data + texto, o texto costuma ser o último token
	word = tokens[-1]
	return word[: max(1, letters)].upper()

