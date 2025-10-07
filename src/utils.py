from __future__ import annotations

import math
import os
import re
from typing import Optional


def ensure_directory(path: str) -> None:
	if not path:
		return
	os.makedirs(path, exist_ok=True)


def sanitize_string(value: object) -> str:
	text = str(value or "").strip()
	return text


def parse_brazilian_currency(value: object) -> Optional[float]:
	"""Converte strings como "R$ 31,20" ou "31,20" para float 31.20.
	Retorna None quando o valor não for parseável.
	"""
	if value is None:
		return None
	text = str(value).strip()
	if not text or text.upper() == "#VALUE!":
		return None
	# Remove R$, espaços e pontos de milhar
	text = text.replace("R$", "").replace(" ", "")
	# Troca vírgula por ponto
	text = text.replace(".", "").replace(",", ".")
	try:
		return float(text)
	except ValueError:
		return None

