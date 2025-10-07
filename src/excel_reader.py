from __future__ import annotations

from typing import Dict, List

from openpyxl import load_workbook

from src.utils import parse_brazilian_currency, sanitize_string


def _normalize(text: str) -> str:
	return str(text or "").strip().lower()


def load_products_from_excel(
	excel_path: str,
	sheet_name: str,
	column_mapping: Dict[str, str],
	start_row: int = 2,
	limit: int = 0,
) -> List[Dict]:
	"""Lê a planilha no formato XLSX usando openpyxl e retorna itens."""
	wb = load_workbook(excel_path, data_only=True)
	if sheet_name not in wb.sheetnames:
		raise ValueError(f"A planilha '{sheet_name}' não existe no arquivo.")
	ws = wb[sheet_name]

	# Cabeçalho na linha 1
	headers: Dict[str, int] = {}
	for col_idx, cell in enumerate(ws[1], start=1):
		headers[_normalize(cell.value)] = col_idx

	mapping = {k: _normalize(v) for k, v in column_mapping.items()}

	first_data_row = max(2, start_row)
	rows_iter = ws.iter_rows(min_row=first_data_row, values_only=True)

	products: List[Dict] = []
	processed = 0
	excel_row_index = first_data_row
	for values in rows_iter:
		item: Dict[str, object] = {"__row_index__": excel_row_index}

		def get(col_key: str) -> object:
			col_name = mapping.get(col_key)
			if not col_name:
				return ""
			col_idx = headers.get(col_name)
			if not col_idx:
				return ""
			return values[col_idx - 1]

		item["id"] = sanitize_string(get("id"))
		item["descricao"] = sanitize_string(get("descricao"))
		item["setor"] = sanitize_string(get("setor"))
		item["grupo"] = sanitize_string(get("grupo"))
		item["fornecedor"] = sanitize_string(get("fornecedor"))

		item["custo"] = parse_brazilian_currency(get("custo"))
		item["venda"] = parse_brazilian_currency(get("venda"))

		qtd_raw = get("quantidade")
		try:
			item["quantidade"] = int(float(str(qtd_raw or "0").replace(",", ".")))
		except Exception:
			item["quantidade"] = 0

		if str(item.get("descricao", "")).strip():
			products.append(item)
			processed += 1
			if limit and processed >= limit:
				break

		excel_row_index += 1

	return products
