"""Valida a configuração entregue e executa as células do notebook com o demo em /tmp."""

import contextlib
import csv
import io
import json
import os
import tempfile
import unittest
from pathlib import Path

from examples.generate_demo import generate
from pre_ingesta.config import load_config


class DeliveryTests(unittest.TestCase):
    def test_delivered_notebook_with_synthetic_example(self):
        project = Path(__file__).resolve().parents[1]
        notebook = json.loads((project / "index.ipynb").read_text(encoding="utf-8"))
        self.assertEqual(notebook["nbformat"], 4)
        cells = [c for c in notebook["cells"] if c["cell_type"] == "code"]
        self.assertEqual(len(cells), 2)
        config = json.loads((project / "config.example.json").read_text(encoding="utf-8"))
        cwd = Path.cwd()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            (root / "config.json").write_text(json.dumps(config), encoding="utf-8")
            generate(root)
            load_config(root / "config.json")
            namespace = {}
            try:
                os.chdir(root)
                with contextlib.redirect_stdout(io.StringIO()):
                    for cell in cells:
                        exec(compile("".join(cell["source"]), "index.ipynb", "exec"), namespace)
                    first = namespace["summary"]
                    for cell in cells:
                        exec(compile("".join(cell["source"]), "index.ipynb", "exec"), namespace)
                self.assertEqual(first["status"], "success")
                self.assertEqual(first["first_processed"], 4)
                second = namespace["summary"]
                self.assertEqual(second["status"], "success")
                self.assertEqual(second["skipped"], 4)
                expected = {"txt_file_metadata.csv": {"Memoria_calculo_emitidas_202601.txt"},
                            "csv_file_metadata.csv": {"balancete.csv", "BASE_PREMIOS.csv", "BASE_SINISTROS.csv", "GRUPO_RAMOS.csv"}}
                for summary in (first, second):
                    self.assertEqual({Path(m["path"]).name: m["files"] for m in summary["metadata"]},
                                     {name: len(tables) for name, tables in expected.items()})
                for name, tables in expected.items():
                    with (root / "examples/output" / name).open(encoding="utf-8", newline="") as stream:
                        self.assertEqual({row["TableOrFileName"] for row in csv.DictReader(stream)}, tables)
            finally:
                os.chdir(cwd)

