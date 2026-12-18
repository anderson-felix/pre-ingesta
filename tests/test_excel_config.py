"""Configurações Excel parciais, sem acessar o compartilhamento operacional."""

import contextlib
import csv
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from pre_ingesta import run
from pre_ingesta.config import load_config


class ExcelConfigTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.path = self.root / "config.xlsx"

    def save(self, sheets):
        book = Workbook()
        book.remove(book.active)
        for name, rows in sheets.items():
            sheet = book.create_sheet(name)
            for row in rows:
                sheet.append(row)
        book.save(self.path)
        book.close()

    def execute(self):
        with contextlib.redirect_stdout(io.StringIO()):
            result = run(self.path)
        self.assertEqual(result["status"], "success", result)
        return result

    def test_one_file_only_one_sheet_no_settings_or_metadata(self):
        (self.root / "base.csv").write_text("Codigo;Nome\n001;Ana\n", encoding="utf-8")
        self.save({"CSV-encoding-conversor": [
            ["source_path", "ID", "final_path", "encoding", "delimiter", "have_mes_ref"],
            ["base.csv", "base", "out", "utf-8", ";", False],
        ]})
        result = self.execute()
        self.assertEqual(result["found"], 1)
        self.assertEqual(result["metadata"], [])
        with (self.root / "out/base.csv").open(encoding="utf-8", newline="") as stream:
            self.assertEqual(list(csv.reader(stream)), [["Codigo", "Nome", "nome_arquivo"], ["001", "Ana", "base.csv"]])

    def test_two_files_then_disable_and_omit_with_same_history(self):
        (self.root / "base 202609.csv").write_text("Nome\nAna\n", encoding="utf-8")
        (self.root / "texto.txt").write_text("Nome|Valor\nAna|1\n", encoding="utf-8")
        sheets = {
            "txt-tunnel": [["ativo", "id", "source_path", "final_path"], ["Sim", "texto", "texto.txt", "out"]],
            "xlsx-to-csv": [],
            "mdb-to-csv": [["id", "source_path", "tabs"]],
            "csv-encoding-conversor": [
                ["ativo", "id", "source_path", "final_path", "encoding", "delimiter", "have_mes_ref", "mes_ref_separator"],
                [None, None],
                ["Não", "ignorar", "ausente.csv", "outra", "inválido", None, "inválido"],
                [None, "base", "base.csv", "out", "utf-8", ",", "Sim", "<espaço>"],
            ],
            "settings": [["parametro", "valor"], ["mes_ref", 202609], ["continue_on_error", "Não"]],
            "metadata-builder": [["id", "ativo"], ["catalogo", 0]],
        }
        self.save(sheets)
        result = self.execute()
        self.assertEqual(result["first_processed"], 2)
        self.assertEqual({Path(p).name for p in result["outputs"]}, {"base_202609.csv", "texto.txt"})
        self.assertFalse((self.root / "outra").exists())
        original = (self.root / "out/texto.txt").read_bytes()
        sheets["txt-tunnel"][1][0] = "Não"
        for _ in range(2):
            self.save(sheets)
            partial = self.execute()
            self.assertEqual((partial["found"], partial["skipped"]), (1, 1))
            self.assertEqual((self.root / "out/texto.txt").read_bytes(), original)
            sheets.pop("txt-tunnel", None)

    def test_glob_does_not_ingest_config_and_preserves_lists_and_masks(self):
        data = Workbook()
        for title in ("Uma", "Outra", "Ignorada"):
            sheet = data.create_sheet(title)
            sheet.append(["Codigo"])
            sheet.append([12])
        data.save(self.root / "entrada.xlsx")
        data.close()
        self.save({"xlsx-to-csv": [
            ["id", "source_path", "final_path", "have_mes_ref", "tabs", "column_formats"],
            ["livro", "*.xlsx", "out", "Não", "Uma; Outra", "Codigo=0000"],
        ]})
        result = self.execute()
        self.assertEqual(result["found"], 1)
        self.assertEqual({Path(p).name for p in result["outputs"]}, {"Uma.csv", "Outra.csv"})
        self.assertIn('"0012"', (self.root / "out/Uma.csv").read_text(encoding="utf-8"))

    def test_metadata_rules_join_by_id_and_pattern_without_sheet_order(self):
        self.save({
            "overrides": [
                ["job_id", "file_pattern", "column", "type", "nullable", "date_format"],
                ["csv", "*.csv", "Nome", "String", "Não"],
                ["csv", "*.csv", "Data", "DateTime", "Sim", "%d/%m/%Y"],
            ],
            "txt_formats": [
                ["job_id", "file_pattern", "encoding", "delimiter", "has_header", "fields"],
                ["txt", "*.txt", "utf-8", "|", False, "ID\nNome"],
            ],
            "metadata-builder": [
                ["id", "source_paths", "final_path", "extensions", "output_filename", "sample_bytes"],
                ["csv", "dados\nmapas", "out", ".csv", "meta.csv", "1500"],
                ["txt", "dados", "out", ".txt", "texto.csv"],
            ],
        })
        first, second = load_config(self.path)["metadata-builder"]
        self.assertEqual(first["sample_bytes"], 1500)
        self.assertEqual(list(map(Path, first["source_paths"])), [self.root / "dados", self.root / "mapas"])
        self.assertEqual(first["overrides"], [{"file_pattern": "*.csv", "columns": {
            "Nome": {"type": "String", "nullable": False},
            "Data": {"type": "DateTime", "nullable": True, "date_format": "%d/%m/%Y"},
        }}])
        self.assertEqual(second["txt_formats"][0]["fields"], ["ID", "Nome"])
        self.assertFalse(second["txt_formats"][0]["has_header"])

    def test_invalid_active_data_fails_before_processing(self):
        for sheets, error in [
            ({"txt-tunnel": [["id", " ID "], ["a", "b"]]}, "cabeçalho duplicado"),
            ({"settings": [["parametro", "valor"], ["mes_ref", 202613]]}, "mes_ref"),
            ({"txt-tunnel": [["id", "source_path"], ["a", "=1+1"]]}, "B2"),
            ({"txt-tunnel": [["id", "ativo"], ["a", "talvez"]]}, "linha 2.*ativo"),
            ({"txt-tunnel": [["source_path"], ["teste.txt"]]}, "linha 2.*id"),
            ({"xlsx-to-cvs": [["id"], ["a"]]}, "desconhecida"),
        ]:
            with self.subTest(error=error):
                self.save(sheets)
                with self.assertRaisesRegex(ValueError, error):
                    run(self.path)
                self.assertFalse((self.root / "logs").exists())

