import argparse
import csv
import os
from datetime import datetime
from typing import Dict

import yaml

from src.excel_reader import load_products_from_excel
from src.ui_automation import NanoUiAutomation
from src.ui_automation_pyauto import NanoUiAutomationPyAuto
from src.utils import ensure_directory


def parse_args() -> argparse.Namespace:
	parser = argparse.ArgumentParser(description="Importador RPA para cadastro de produtos no Nano")
	parser.add_argument("--excel", required=True, help="Caminho do arquivo XLSX com os produtos")
	parser.add_argument("--sheet", required=False, help="Nome da planilha (sobrepõe o config.yaml)")
	parser.add_argument("--start-row", type=int, default=2, help="Linha inicial (1-index, cabeçalho = 1)")
	parser.add_argument("--end-row", type=int, default=0, help="Linha final inclusiva (0 = até o fim)")
	parser.add_argument("--limit", type=int, default=0, help="Número máximo de linhas a processar (0 = todas)")
	parser.add_argument("--backend", choices=["uia", "pyauto"], default=None, help="Mecanismo de automação: uia ou pyauto")
	parser.add_argument("--dry-run", type=lambda v: v.lower() in {"1","true","t","yes","y"}, default=True,
					help="Se true, não clica/salva; apenas simula")
	return parser.parse_args()


def load_config() -> Dict:
	with open("config.yaml", "r", encoding="utf-8") as f:
		return yaml.safe_load(f)


def write_result_row(csv_path: str, row_index: int, status: str, message: str) -> None:
	ensure_directory(os.path.dirname(csv_path))
	file_exists = os.path.exists(csv_path)
	with open(csv_path, "a", newline="", encoding="utf-8") as f:
		writer = csv.writer(f)
		if not file_exists:
			writer.writerow(["timestamp", "row_index", "status", "message"])  # header
		writer.writerow([datetime.now().isoformat(timespec="seconds"), row_index, status, message])


def main() -> None:
	args = parse_args()
	config = load_config()

	sheet_name = args.sheet or config.get("excel", {}).get("sheet_name")
	if not sheet_name:
		raise SystemExit("Defina 'excel.sheet_name' no config.yaml ou passe --sheet")

	computed_limit = 0
	if args.end_row and args.end_row > 0:
		if args.end_row < args.start_row:
			raise SystemExit("--end-row deve ser maior ou igual a --start-row")
		computed_limit = (args.end_row - args.start_row + 1)
	limit = computed_limit or args.limit

	products = load_products_from_excel(
		excel_path=args.excel,
		sheet_name=sheet_name,
		column_mapping=config.get("excel", {}).get("columns", {}),
		start_row=args.start_row,
		limit=limit,
	)

	results_csv = os.path.join("run_logs", "import_log.csv")

	# Seleção de backend
	backend = args.backend or config.get("app", {}).get("backend") or "pyauto"
	if backend == "pyauto":
		ui = NanoUiAutomationPyAuto(config=config)
	else:
		ui = NanoUiAutomation(config=config)

	if not args.dry_run:
		ui.ensure_app_ready()

	for item in products:
		row_index = item.get("__row_index__", -1)
		try:
			if args.dry_run:
				print(f"[DRY-RUN] Cadastraria produto id={item.get('id')} descricao={item.get('descricao')}")
			else:
				ui.create_or_update_product(item)
			write_result_row(results_csv, row_index, "OK", "")
		except Exception as exc:
			write_result_row(results_csv, row_index, "ERRO", str(exc))


if __name__ == "__main__":
	main()
