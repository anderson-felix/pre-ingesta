"""Execução por terminal com o mesmo orquestrador usado pelo notebook."""

import argparse
from .orchestrator import run

parser = argparse.ArgumentParser(description="Preparação de arquivos antes da ingestão")
parser.add_argument("config", nargs="?", default="config.xlsx", help="Planilha de configuração (padrão: config.xlsx)")
args = parser.parse_args()
summary = run(args.config)
raise SystemExit(1 if summary["status"] == "failed" else 0)
