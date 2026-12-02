"""Reproduz WinError 59 ao resolver saídas inexistentes, sem acessar shares."""

import contextlib
import io
import json
import ntpath
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from pre_ingesta.config import load_config
from pre_ingesta.history import History
from pre_ingesta.orchestrator import Runner


class FakeMdb:
    def inspect(self, source, job, stage):
        return ["GRUPO_RAMOS", "MOV_RAMOS"]


@unittest.skipUnless(os.name == "nt", "Regressão UNC no Windows")
class UncPreflightTests(unittest.TestCase):
    def test_real_output_attribute_error_is_not_hidden(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            (root / "BASE_202608.csv").write_text("A\n001\n", encoding="utf-8")
            config = {"csv-encoding-conversor": [{"id": "csv", "source_path": "BASE_202608.csv", "final_path": "out", "encoding": "utf-8", "delimiter": ",", "have_mes_ref": True}]}
            config_path = root / "config.json"
            config_path.write_text(json.dumps(config), encoding="utf-8")
            runner = Runner(load_config(config_path))
            runner.history = History(root / "history.json")
            runner.log_file = root / "events.jsonl"
            real_exists = Path.exists

            def failing_exists(path):
                if path.parent == root / "out":
                    error = OSError(59, "An unexpected network error occurred", str(path))
                    error.winerror = 59
                    raise error
                return real_exists(path)

            with patch.object(Path, "exists", failing_exists), contextlib.redirect_stdout(io.StringIO()):
                tasks = runner.preflight()
            self.assertEqual(tasks, [])
            failure = runner.summary["failures"][0]
            self.assertEqual(failure["operation"], "validate_output_paths")
            self.assertEqual(failure["winerror"], 59)
            self.assertEqual(os.path.normcase(failure["error_path"]), os.path.normcase(str(root / "out/BASE_202608.csv")))
            self.assertNotIn("last_success", next(iter(runner.history.data["entries"].values())))

    def test_excel_and_mdb_plan_without_resolving_nonexistent_network_outputs(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            workbook = Workbook()
            workbook.active.title = "BASE_PREMIOS"
            workbook.active.append(["Codigo"])
            workbook.active.append(["001"])
            workbook.save(root / "Base_RVNE_202608.xlsx")
            workbook.close()
            (root / "FIP_BRA_202608_30092026.mdb").write_bytes(b"synthetic backend fixture")
            out = r"\\servidor\share\Mensal"
            config = {"xlsx-to-csv": [{"id": "rvne", "source_path": "Base_RVNE_202608.xlsx", "final_path": out, "tabs": "*", "have_mes_ref": True}],
                      "mdb-to-csv": [{"id": "fip", "source_path": "FIP_BRA_202608_30092026.mdb", "final_path": out, "tabs": "*", "have_mes_ref": True, "mes_ref_regex": r"^FIP_BRA_(?P<mes_ref>[0-9]{6})_[0-9]{8}$"}]}
            config_path = root / "config.json"
            config_path.write_text(json.dumps(config), encoding="utf-8")
            real_resolve, real_exists = Path.resolve, Path.exists

            def is_unc(path):
                return ntpath.splitdrive(str(path))[0].startswith("\\\\")

            def broken_network_resolve(path, *args, **kwargs):
                if is_unc(path):
                    error = OSError(59, "An unexpected network error occurred", str(path.parent))
                    error.winerror = 59
                    raise error
                return real_resolve(path, *args, **kwargs)

            def exists(path):
                return False if is_unc(path) else real_exists(path)

            with patch.object(Path, "resolve", broken_network_resolve), patch.object(Path, "exists", exists):
                runner = Runner(load_config(config_path), mdb_backend=FakeMdb())
                runner.history = History(root / "history.json")
                runner.log_file = root / "events.jsonl"
                with contextlib.redirect_stdout(io.StringIO()):
                    tasks = runner.preflight()
            self.assertEqual(runner.summary["failures"], [])
            self.assertEqual(len(tasks), 2)
            self.assertEqual(sum(len(t["outputs"]) for t in tasks), 3)
            self.assertEqual({t["processor"] for t in tasks}, {"xlsx-to-csv", "mdb-to-csv"})
