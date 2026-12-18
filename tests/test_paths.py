"""Regressões de UNC/prefixo longo; a validação operacional não acessa a rede."""

import fnmatch
import json
import ntpath
import os
import tempfile
import unittest
from pathlib import Path, PureWindowsPath
from unittest.mock import patch

from pre_ingesta.common import canonical, digest, mes_ref, within
from pre_ingesta.config import CONVERTERS, load_config, resolve
from pre_ingesta.discovery import discover, monthly_path
from pre_ingesta.paths import has_glob
from pre_ingesta.history import History, identity
from pre_ingesta.metadata import catalog_path, catalog_roots


class GlobPathTests(unittest.TestCase):
    def test_windows_namespace_is_not_a_glob(self):
        for value in (r"\\?\C:\Dados\Mensal", r"\\?\UNC\servidor\share\Mensal", "//?/UNC/servidor/share/Mensal", r"\\servidor\share\Mensal"):
            with self.subTest(value=value):
                self.assertFalse(has_glob(value))

    def test_real_glob_is_still_rejected(self):
        for tail in ("*.csv", "file?.csv", "[12].csv", "file].csv"):
            with self.subTest(tail=tail):
                self.assertTrue(has_glob(r"\\?\UNC\servidor\share" + "\\" + tail))


@unittest.skipUnless(os.name == "nt", "Sintaxe de caminhos Windows")
class WindowsPathTests(unittest.TestCase):
    def test_unc_comparison_does_not_resolve_network_paths(self):
        network_error = OSError(59, "An unexpected network error occurred")
        network_error.winerror = 59
        normal = r"\\servidor\share\Mensal\Base_202608__ABA.csv"
        extended = r"\\?\UNC\servidor\share\Mensal\Base_202608__ABA.csv"
        with patch.object(Path, "resolve", side_effect=network_error):
            self.assertEqual(canonical(normal), canonical(extended))
            self.assertTrue(within(extended, r"\\servidor\share\Mensal"))
            self.assertFalse(within(extended, r"\\servidor\share\Mensal_OUTRA"))

    def test_history_keeps_success_from_old_extended_unc_identity(self):
        source = r"\\?\UNC\servidor\share\BASE_202608.xlsx"
        success = {"processor": "xlsx-to-csv", "job_id": "rvne", "source": source,
                   "status": "success", "mtime_ns": 123, "size_bytes": 456,
                   "config_signature": "signature", "outputs": [{"path": r"\\?\UNC\servidor\share\out\BASE_202608__ABA.csv"}]}
        old_key = digest({"processor": success["processor"], "job_id": success["job_id"], "source": source.lower()})
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "history.json"
            path.write_text(json.dumps({"version": 1, "entries": {old_key: {"last_success": success, "last_attempt": success}}}), encoding="utf-8")
            history = History(path)
            key = identity("xlsx-to-csv", {"id": "rvne"}, r"\\servidor\share\BASE_202608.xlsx")
            self.assertEqual(history.entry(key)["last_success"], success)
            self.assertEqual(history.owners()[canonical(success["outputs"][0]["path"])], key)

    def test_unc_is_preserved_by_resolve_without_io(self):
        value = r"\\servidor\share\Dados\arquivo.csv"
        self.assertEqual(resolve(Path.cwd(), value), value)

    def test_single_root_backslash_and_drive_relative_are_rejected(self):
        for value in (r"\servidor\share\Dados", r"C:Dados\arquivo.csv"):
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, "Caminho"):
                resolve(Path.cwd(), value)

    def test_extended_local_destination_and_metadata_root_load(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            data = "\\\\?\\" + str(root / "out")
            config = {
                "csv-encoding-conversor": [{"id": "csv", "source_path": "in/*.csv", "final_path": data,
                    "encoding": "utf-8", "delimiter": ",", "have_mes_ref": False}],
                "metadata-builder": [{"id": "metadata", "source_path": data, "final_path": "metadata", "output_filename": "meta.csv"}],
            }
            path = root / "config.json"
            path.write_text(json.dumps(config), encoding="utf-8")
            loaded = load_config(path)
            self.assertEqual(loaded["csv-encoding-conversor"][0]["final_path"], data)
            self.assertFalse((root / "out").exists())

    def test_literal_extended_file_discovery_does_not_use_glob(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            source = root / "input.csv"
            source.write_text("A\n001\n", encoding="utf-8")
            job = {"source_path": "\\\\?\\" + str(source), "final_path": str(root / "out")}
            config = {"settings": {"history_path": str(root / "state.json"), "log_path": str(root / "logs")}, "metadata-builder": []}
            config.update({name: [] for name in CONVERTERS})
            config["csv-encoding-conversor"] = [job]
            with patch("pre_ingesta.discovery.glob.iglob", side_effect=AssertionError("Caminho literal não deve usar glob")):
                self.assertEqual(len(discover(job, "csv-encoding-conversor", config)), 1)

    def test_real_glob_error_identifies_job_and_path(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "config.json"
            path.write_text(json.dumps({"txt-tunnel": [{"id": "job_com_erro", "source_path": "in/*.txt", "final_path": "out/*"}]}), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, r"job_com_erro.*final_path não aceita glob:.*out"):
                load_config(path)

    def test_operational_config_static_validation_without_network(self):
        path = Path(__file__).resolve().parents[1] / "config.xlsx"

        def lexical(value):
            return ntpath.normcase(ntpath.abspath(os.fspath(value)))

        # Only replace filesystem canonicalization; all Excel/type/selector/path
        # and contract validation still runs. Never discover or execute jobs here.
        with patch("pre_ingesta.config.canonical", side_effect=lexical), patch("pre_ingesta.common.canonical", side_effect=lexical):
            config = load_config(path)
        for section in CONVERTERS:
            for job in config[section]:
                self.assertTrue(PureWindowsPath(job["source_path"]).is_absolute())
                self.assertTrue(PureWindowsPath(job["final_path"]).is_absolute())
                self.assertFalse(has_glob(job["final_path"]))
                if job.get("have_mes_ref"):
                    month = config["settings"]["mes_ref"]
                    pattern = monthly_path(Path(job["source_path"]), job, month)
                    if not has_glob(pattern):
                        self.assertEqual(mes_ref(pattern, job), month)
        for job in config["metadata-builder"]:
            roots = catalog_roots(job)
            self.assertTrue(all(root.is_absolute() and not has_glob(root) for root in roots))
            for source_job in config["txt-tunnel"]:
                source = Path(source_job["source_path"])
                if source_job.get("have_mes_ref"):
                    source = monthly_path(source, source_job, config["settings"]["mes_ref"])
                target = Path(source_job["final_path"]) / (source_job.get("prefix", "") + source.name)
                for root in roots:
                    if target.is_relative_to(root) and (job["recursive"] or target.parent == root):
                        relative = catalog_path(target, root, job).as_posix()
                        # Zero regras usa a detecção do notebook; duas regras são ambíguas.
                        self.assertLessEqual(sum(fnmatch.fnmatchcase(relative, rule["file_pattern"]) for rule in job["txt_formats"]), 1)
                        break
