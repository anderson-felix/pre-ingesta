"""Todos os testes usam TemporaryDirectory; nenhum caminho produtivo é acessado."""

import contextlib
import csv
import io
import json
import os
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from pre_ingesta import run
from pre_ingesta.common import locks, mes_ref, normalize_headers
from pre_ingesta.config import load_config
from pre_ingesta.converters import MdbBackend
from pre_ingesta.metadata import COLUMNS


class FakeMdb:
    def __init__(self, tables=("GRUPO_RAMOS", "MOV_RAMOS"), incomplete=False):
        self.tables, self.incomplete = list(tables), incomplete

    def inspect(self, source, job, stage):
        return self.tables

    def extract(self, source, job, names, stage, *, headers_only=False):
        result = {}
        for i, name in enumerate(names):
            if self.incomplete and i == len(names) - 1:
                break
            path = Path(stage) / f"raw-{i}.csv"
            path.write_text("Código,Valor\n" + ("" if headers_only else "001,123.4567890123456789\n"), encoding="utf-8")
            result[name] = path
        return result


class PipelineTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        (self.root / "in").mkdir()
        self.config_path = self.root / "config.json"
        self.cfg = {"settings": {"history_path": "state/history.json", "log_path": "logs", "continue_on_error": True},
                    "csv-encoding-conversor": [], "xlsx-to-csv": [], "mdb-to-csv": [], "txt-tunnel": [],
                    "metadata-builder": [{"id": "metadata", "source_path": "out", "final_path": ".", "output_filename": "file_metadata.csv"}]}

    def add_job(self, processor="csv-encoding-conversor", **options):
        job = {"id": "job", "source_path": "in/*", "final_path": "out/MENSAL"}
        if processor not in ("txt-tunnel",):
            job["have_mes_ref"] = True
        if processor == "csv-encoding-conversor":
            job.update(encoding="windows-1252", delimiter=";")
        if processor in ("xlsx-to-csv", "mdb-to-csv"):
            job["tabs"] = ["*"]
        job.update(options)
        self.cfg[processor].append(job)
        return job

    def source(self, name="BASE_202601.csv", content="Código;Descrição;Valor\n001;NA;12345678901234567890\n"):
        path = self.root / "in" / name
        path.write_bytes(content.encode("cp1252"))
        return path

    def workbook(self, name="BASE_202602.xlsx", sheets=None):
        wb = Workbook()
        wb.remove(wb.active)
        for title, rows in (sheets or {"PREMIOS": [["Código", "Valor"], ["001", "NA"]], "SINISTROS": [["ID"], ["0002"]]}).items():
            sheet = wb.create_sheet(title)
            for row in rows:
                sheet.append(row)
        path = self.root / "in" / name
        wb.save(path)
        wb.close()
        return path

    def execute(self, **kwargs):
        self.config_path.write_text(json.dumps(self.cfg, ensure_ascii=False), encoding="utf-8")
        with contextlib.redirect_stdout(io.StringIO()):
            return run(self.config_path, **kwargs)

    def read_csv(self, path):
        with Path(path).open(encoding="utf-8", newline="") as stream:
            return list(csv.reader(stream))

    def history(self):
        return json.loads((self.root / "state/history.json").read_text(encoding="utf-8"))["entries"]

    def test_csv_full_contract(self):
        self.add_job()
        self.source(content='"Código";"Descrição; especial";Valor\n001;"ação, com ""aspas""\ne outra linha";NULL\n002;NA;12345678901234567890\n003;;\n')
        result = self.execute()
        self.assertEqual(result["status"], "success")
        output = self.root / "out/MENSAL/BASE_202601.csv"
        self.assertFalse(output.read_bytes().startswith(b"\xef\xbb\xbf"))
        self.assertEqual(output.read_text(encoding="utf-8"),
                         '"Codigo","Descricao_especial","Valor","nome_arquivo","mes_ref"\n'
                         '"001","ação, com ""aspas""\ne outra linha","NULL","BASE_202601.csv","202601"\n'
                         '"002","NA","12345678901234567890","BASE_202601.csv","202601"\n'
                         '"003","","","BASE_202601.csv","202601"\n')
        rows = self.read_csv(output)
        self.assertEqual(rows[0], ["Codigo", "Descricao_especial", "Valor", "nome_arquivo", "mes_ref"])
        self.assertEqual(rows[1], ["001", 'ação, com "aspas"\ne outra linha', "NULL", "BASE_202601.csv", "202601"])
        self.assertEqual(rows[2][1:3], ["NA", "12345678901234567890"])
        self.assertTrue(next(iter(self.history().values()))["last_success"]["outputs"][0]["header_mapping"])

    def test_output_prefix_per_job(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/Balancete.csv", prefix="BRA_")
        self.add_job("xlsx-to-csv", id="excel", source_path="in/RVNE.xlsx", prefix="XL-")
        self.add_job("mdb-to-csv", id="access", source_path="in/FIP.mdb", prefix="FIP")
        self.add_job("txt-tunnel", id="txt", source_path="in/Memoria.txt", prefix="TXT_")
        self.cfg["metadata-builder"][0]["prefix"] = "Catalogo_"
        self.source("Balancete_202608.csv")
        self.workbook("RVNE_202608.xlsx")
        self.source("FIP_202608.mdb", "mock")
        txt = self.source("Memoria.txt", "Codigo;Texto\n001;ação\n")
        result = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(result["status"], "success", result["failures"])
        origins = {
            "BRA_Balancete_202608.csv": "Balancete_202608.csv",
            "XLPREMIOS_202608.csv": "RVNE_202608.xlsx",
            "XLSINISTROS_202608.csv": "RVNE_202608.xlsx",
            "FIPGRUPO_RAMOS_202608.csv": "FIP_202608.mdb",
            "FIPMOV_RAMOS_202608.csv": "FIP_202608.mdb",
        }
        expected = set(origins) | {"TXT_Memoria.txt"}
        self.assertEqual({Path(p).name for p in result["outputs"]}, expected)
        for output in map(Path, result["outputs"]):
            if output.name in origins:
                self.assertEqual(self.read_csv(output)[1][-2:], [origins[output.name], "202608"])
                content = output.read_text(encoding="utf-8")
                self.assertTrue(content.startswith(('"Codigo",', '"ID",')))
                self.assertIn(f'"{origins[output.name]}","202608"', content)
            else:
                self.assertEqual(output.read_bytes(), txt.read_bytes().replace(b";", b"|"))
        catalog = Path(result["metadata"][0]["path"])
        self.assertEqual(catalog.name, "Catalogo_file_metadata.csv")
        self.assertNotIn(b'"', catalog.read_bytes())
        self.assertEqual(self.read_csv(catalog)[0], COLUMNS)
        self.assertEqual({row[1] for row in self.read_csv(catalog)[1:]},
                         {"BRA_Balancete.csv", "XLPREMIOS.csv", "XLSINISTROS.csv", "FIPGRUPO_RAMOS.csv", "FIPMOV_RAMOS.csv", "TXT_Memoria.txt"})
        self.assertEqual(self.execute(mdb_backend=FakeMdb())["skipped"], 4)

    def test_empty_prefix_keeps_legacy_history_and_changed_prefix_uses_new_name(self):
        job = self.add_job()
        self.source()
        previous = Path(self.execute()["outputs"][0])
        for blank in ("", None, "   "):
            job["prefix"] = blank
            self.assertEqual(self.execute()["skipped"], 1)
        original = previous.read_bytes()
        job["prefix"] = "BRA_"
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["reprocessed"], 1)
        self.assertEqual(Path(result["outputs"][0]).name, "BRA_BASE_202601.csv")
        self.assertEqual(previous.read_bytes(), original)
        self.assertEqual({r[1] for r in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"BRA_BASE.csv"})
        self.assertEqual(self.execute()["metadata"][0]["files"], 1)

    def test_headers_deterministic_and_unique(self):
        names, _ = normalize_headers(["A", "A", "A_2", "", "á", "!!!", "Descrição/Valor"])
        self.assertEqual(names, ["A", "A_3", "A_2", "coluna_4", "a_4", "coluna_6", "Descricao_Valor"])

    def test_invalid_competence(self):
        self.add_job()
        for filename in ("BASE.csv", "BASE_202613.csv", "BASE_202600.csv", "BASE_202601_BRA.csv", "BASE_20261.csv"):
            with self.subTest(filename=filename):
                self.source(filename)
        result = self.execute()
        self.assertEqual(len([f for f in result["failures"] if f["stage"] == "preflight"]), 5)
        self.assertFalse(list((self.root / "out").rglob("*.csv")))

    def test_without_competence_does_not_drop_business_column(self):
        self.add_job(have_mes_ref=False)
        self.source("BASE.csv", "mes_ref;valor\nlegado;001\n")
        self.assertEqual(self.execute()["status"], "success")
        self.assertEqual(self.read_csv(self.root / "out/MENSAL/BASE.csv"), [["mes_ref", "valor", "nome_arquivo"], ["legado", "001", "BASE.csv"]])

    def test_without_competence_no_column_created(self):
        self.add_job(have_mes_ref=False)
        self.source("BASE.csv")
        self.execute()
        self.assertNotIn("mes_ref", self.read_csv(self.root / "out/MENSAL/BASE.csv")[0])

    def test_without_competence_business_column_accepts_metadata_override(self):
        self.add_job(have_mes_ref=False)
        self.source("BASE.csv", "mes_ref;valor\n42;001\n")
        self.cfg["metadata-builder"][0]["overrides"] = [{"file_pattern": "**/*.csv", "columns": {"mes_ref": {"type": "Integer"}}}]
        self.assertEqual(self.execute()["status"], "success")
        self.assertTrue(any(row[2:4] == ["mes_ref", "Integer"] for row in self.read_csv(self.root / "file_metadata.csv")))

    def test_explicit_legacy_regex(self):
        self.add_job(mes_ref_regex=r"_(?P<mes_ref>[0-9]{6})_BRA$")
        self.source("FIP_SUSEP_202603_BRA.csv")
        self.assertEqual(self.execute()["status"], "success")
        self.assertEqual(self.read_csv(self.root / "out/MENSAL/FIP_SUSEP_202603_BRA.csv")[1][-1], "202603")
        self.assertEqual({row[1] for row in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"FIP_SUSEP_BRA.csv"})

    def test_global_mes_ref_rollover(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/BASE.csv")
        self.add_job(id="fixo", source_path="in/FIXO_202601.csv", have_mes_ref=False)
        for name in ["BASE_202608.csv", "BASE_202609.csv", "BASE.csv", "FIXO_202601.csv"]:
            self.source(name)
        first = self.execute()
        self.assertEqual(first["status"], "success", first["failures"])
        self.assertEqual({Path(p).name for p in first["outputs"]}, {"BASE_202608.csv", "FIXO_202601.csv"})
        self.cfg["settings"]["mes_ref"] = "202609"
        second = self.execute()
        self.assertEqual(second["status"], "success", second["failures"])
        self.assertEqual(second["skipped"], 1)
        self.assertEqual([Path(p).name for p in second["outputs"]], ["BASE_202609.csv"])
        self.assertEqual(self.read_csv(second["outputs"][0])[1][-2:], ["BASE_202609.csv", "202609"])
        self.assertEqual(second["metadata"][0]["files"], 3)
        self.assertEqual({row[1] for row in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"BASE.csv", "FIXO_202601.csv"})
        self.assertEqual(self.execute()["skipped"], 2)
        (self.root / "in/BASE_202609.csv").unlink()
        missing = self.execute()
        self.assertEqual(missing["status"], "success", missing["failures"])
        self.assertEqual(missing["skipped"], 2)
        self.assertEqual(len(self.read_csv(second["outputs"][0])), 2)

    def test_global_mes_ref_legacy_filename_glob_and_directory(self):
        self.cfg["settings"]["mes_ref"] = "202609"
        job = self.add_job()
        self.source("BASE_202608.csv")
        self.source("BASE_202609.csv")
        self.source("BASE.csv")
        self.source("BASE_202609_extra.csv")
        for pattern in ["in/BASE_202608.csv", "in/BASE_202609.csv", "in/BASE_.csv", "in/BASE_*.csv", "in"]:
            with self.subTest(pattern=pattern):
                job["source_path"] = pattern
                result = self.execute()
                self.assertEqual(result["status"], "success", result["failures"])
                self.assertEqual([Path(f["source"]).name for f in result["files"]], ["BASE_202609.csv"])
        self.cfg["settings"]["mes_ref"] = "202610"
        missing = self.execute()
        self.assertEqual(missing["found"], 0)
        self.assertEqual(missing["status"], "success", missing["failures"])
        self.assertEqual(Path(missing["outputs"][0]).name, "BASE_202610.csv")
        self.assertEqual(Path(missing["files"][0]["header_template"]).name, "BASE_202609.csv")
        self.assertEqual(len(self.read_csv(missing["outputs"][0])), 1)

    def test_missing_month_csv_header_then_real_with_identical_attributes(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/BASE.csv", prefix="BRA_")
        old = self.source("BASE_202606.csv", '"Código\nmovimento";"Débito; líquido"\n001;22\n')
        self.source("BASE_202607.csv", "")  # Modelo mais recente sem cabeçalho.
        self.source("OUTRA_202607.csv", "Errada\nA\n")
        self.source("BASE_202609.csv", "Posterior\nB\n")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        output = Path(result["outputs"][0])
        headers = ["Codigo_movimento", "Debito_liquido", "nome_arquivo", "mes_ref"]
        self.assertEqual(output.name, "BRA_BASE_202608.csv")
        self.assertEqual(self.read_csv(output), [headers])
        self.assertEqual(result["files"][0]["outputs"][0]["record_count"], 0)
        self.assertEqual(Path(result["files"][0]["header_template"]), old)
        self.assertEqual([r[2] for r in self.read_csv(self.root / "file_metadata.csv")[1:]], headers)
        self.assertFalse((old.parent / "BASE_202608.csv").exists())
        self.assertEqual(self.execute()["skipped"], 1)
        current = old.with_name("BASE_202608.csv")
        current.write_bytes(old.read_bytes())
        os.utime(current, ns=(old.stat().st_atime_ns, old.stat().st_mtime_ns))
        actual = self.execute()
        self.assertEqual(actual["reprocessed"], 1)
        self.assertEqual(self.read_csv(output), [headers, ["001", "22", current.name, "202608"]])
        self.assertNotIn("header_template", next(iter(self.history().values()))["last_success"])

    def test_missing_month_xlsx_uses_selected_sheet_headers_and_ignores_body(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("xlsx-to-csv", source_path="in/RVNE.xlsx", tabs=["Saldos", "Mov"])
        self.workbook("RVNE_202610.xlsx", {"Saldos": [["Conta"]], "Mov": [["Errada"]]})
        self.workbook("RVNE_202609.xlsx", {"Saldos": [["Conta"], ["=1/0", 5]], "Mov": [["ID", "Crédito"]], "Ignorar": [["A"]]})
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual({Path(p).name: self.read_csv(p) for p in result["outputs"]}, {
            "Saldos_202608.csv": [["Conta", "coluna_2", "nome_arquivo", "mes_ref"]],
            "Mov_202608.csv": [["ID", "Credito", "nome_arquivo", "mes_ref"]]})
        # Arquivo do mês presente mas inválido precisa seguir a conversão normal.
        self.workbook("RVNE_202608.xlsx", {"Saldos": [["Conta"], ["=1/0"]], "Mov": [["ID"]]})
        failed = self.execute()
        self.assertEqual(failed["failures"][0]["stage"], "convert")
        self.assertEqual(failed["outputs"], [])

    def test_missing_month_mdb_replaces_headers_with_real_input_of_another_date(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("mdb-to-csv", source_path="in/FIP_{mes_ref}_????????.mdb", prefix="AC_",
                     mes_ref_regex=r"^FIP_(?P<mes_ref>[0-9]{6})_[0-9]{8}$")
        self.source("FIP_202607_31082026.mdb", "mock")
        backend = FakeMdb()
        previous = self.execute(mdb_backend=backend)
        self.assertEqual(previous["status"], "success", previous["failures"])
        self.assertEqual(len(previous["outputs"]), 2)
        self.assertEqual({Path(p).name for p in previous["outputs"]}, {"AC_GRUPO_RAMOS_202608.csv", "AC_MOV_RAMOS_202608.csv"})
        for p in previous["outputs"]:
            self.assertEqual(self.read_csv(p), [["Codigo", "Valor", "nome_arquivo", "mes_ref"]])
        self.source("FIP_202608_30092026.mdb", "real")
        failed = self.execute(mdb_backend=FakeMdb(incomplete=True))
        self.assertTrue(failed["failures"])
        self.assertTrue(all(Path(p).is_file() for p in previous["outputs"]))
        real_replace = os.replace

        def interrupt_publication(src, dst):
            if Path(dst).name == "AC_MOV_RAMOS_202608.csv":
                raise PermissionError("interrupção na segunda tabela")
            return real_replace(src, dst)

        with patch("pre_ingesta.orchestrator.os.replace", side_effect=interrupt_publication):
            interrupted = self.execute(mdb_backend=backend)
        self.assertEqual(interrupted["failures"][0]["stage"], "publish")
        actual = self.execute(mdb_backend=backend)
        self.assertEqual(actual["status"], "success", actual["failures"])
        self.assertEqual(set(actual["outputs"]), set(previous["outputs"]))
        self.assertTrue(all(self.read_csv(p)[1][-2:] == ["FIP_202608_30092026.mdb", "202608"] for p in actual["outputs"]))
        self.assertEqual(actual["metadata"][0]["files"], 2)
        self.assertEqual(self.execute(mdb_backend=backend)["skipped"], 1)

    def test_tab_names_without_month_and_collisions_between_workbooks(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("xlsx-to-csv", id="excel", source_path="in/Mapa.xlsx", have_mes_ref=False, prefix="BRA_")
        self.add_job("mdb-to-csv", id="mdb", source_path="in/Arquivo.mdb", have_mes_ref=False)
        self.workbook("Mapa.xlsx", {"Saldos": [["Valor"], [12]]})
        self.source("Arquivo.mdb", "mock")
        result = self.execute(mdb_backend=FakeMdb(tables=["Valores"]))
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual({Path(p).name for p in result["outputs"]}, {"BRA_Saldos.csv", "Valores.csv"})
        self.add_job("xlsx-to-csv", id="outro", source_path="in/Outro.xlsx", have_mes_ref=False, prefix="BRA_")
        self.workbook("Outro.xlsx", {"Saldos": [["Valor"], [900]]})
        collision = self.execute(mdb_backend=FakeMdb(tables=["Valores"]))
        self.assertIn("Colisão de destino", collision["failures"][0]["error"])
        self.assertEqual(self.read_csv(self.root / "out/MENSAL/BRA_Saldos.csv")[1], ["12", "Mapa.xlsx"])

    def test_legacy_tab_files_stay_in_place_after_new_names_are_published(self):
        from pre_ingesta.common import PROCESSOR_VERSIONS
        from pre_ingesta.converters import plan

        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("xlsx-to-csv", source_path="in/Mapa.xlsx", prefix="BRA_")
        self.add_job("mdb-to-csv", id="mdb", source_path="in/FIP_{mes_ref}_????????.mdb",
                     mes_ref_regex=r"^FIP_(?P<mes_ref>[0-9]{6})_[0-9]{8}$")
        book = self.workbook("Mapa_202608.xlsx")
        mdb = self.source("FIP_202608_01092026.mdb", "mock")
        backend = FakeMdb()

        def old_plan(source, processor, job, *args, **kwargs):
            outputs = plan(source, processor, job, *args, **kwargs)
            for output in outputs:
                name = f"{job.get('prefix', '')}{source.stem}__{output['selector']}.csv"
                output["path"] = str(Path(job["final_path"]) / name)
            return outputs

        with patch("pre_ingesta.orchestrator.plan", side_effect=old_plan), patch.dict(
                PROCESSOR_VERSIONS, {"xlsx-to-csv": "1.1.0", "mdb-to-csv": "1.1.0"}):
            original = self.execute(mdb_backend=backend)
        self.assertEqual(original["status"], "success", original["failures"])
        old_bytes = {Path(p): Path(p).read_bytes() for p in original["outputs"]}
        mdb.rename(mdb.with_name("FIP_202608_30092026.mdb"))
        # Enquanto falta a origem, o sucesso anterior continua válido.
        archived = book.rename(self.root / book.name)
        self.workbook("Mapa_202607.xlsx")
        retained = self.execute(mdb_backend=backend)
        self.assertEqual(retained["status"], "success", retained["failures"])
        self.assertFalse((self.root / "out/MENSAL/BRA_PREMIOS_202608.csv").exists())
        archived.rename(book)
        for _ in range(2):
            result = self.execute(mdb_backend=backend)
            self.assertEqual(result["status"], "success", result["failures"])
            names = {r[1] for r in self.read_csv(self.root / "file_metadata.csv")[1:]}
            self.assertEqual(names, {"BRA_PREMIOS.csv", "BRA_SINISTROS.csv", "GRUPO_RAMOS.csv", "MOV_RAMOS.csv"})
            self.assertEqual({p: p.read_bytes() for p in old_bytes}, old_bytes)
        self.assertEqual(result["skipped"], 2)

    def test_missing_month_txt_header_from_configured_fields(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("txt-tunnel", source_path="in/Memoria.txt", have_mes_ref=True, prefix="TXT_")
        self.source("Memoria_202607.txt", "001|ABC\n002|XYZ\n")
        self.cfg["metadata-builder"][0]["txt_formats"] = [
            {"file_pattern": "**/TXT_*.txt", "encoding": "windows-1252", "delimiter": "|",
             "has_header": False, "fields": ["Código", "Valor"]}]
        self.cfg["metadata-builder"][0]["overrides"] = [{"file_pattern": "**/*.txt", "columns": {"Codigo": {"type": "Integer"}}}]
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        output = Path(result["outputs"][0])
        self.assertEqual(output.read_text(encoding="cp1252").splitlines(), ["Código|Valor"])
        real = self.source("Memoria_202608.txt", "12|Atual\n")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(output.read_bytes(), real.read_bytes())
        self.assertEqual({row[1] for row in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"TXT_Memoria.txt"})

    def test_no_matching_template_and_nonmonthly_job(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.cfg["metadata-builder"] = []
        self.add_job(source_path="in/BASE.csv")
        self.add_job(id="fixo", source_path="in/FIXO.csv", have_mes_ref=False)
        self.source("OUTRA_202608.csv")
        self.source("BASE_202613.csv")
        self.source("FIXO_202607.csv")
        result = self.execute()
        self.assertEqual(result["status"], "warning")
        self.assertIn("sem modelo de outra competência", result["warnings"][0])
        self.assertFalse(result["outputs"])

    def test_missing_month_keeps_published_header_if_template_disappears(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/BASE.csv")
        template = self.source("BASE_202607.csv")
        first = self.execute()
        self.assertEqual(first["status"], "success", first["failures"])
        output = Path(first["outputs"][0])
        header = output.read_bytes()
        template.unlink()
        retained = self.execute()
        self.assertEqual(retained["status"], "success", retained["failures"])
        self.assertEqual(retained["skipped"], 1)
        self.assertEqual(output.read_bytes(), header)
        self.assertEqual(retained["metadata"][0]["files"], 1)

    def test_missing_month_preserves_preexisting_and_edited_outputs(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.cfg["metadata-builder"] = []
        self.add_job(source_path="in/BASE.csv")
        self.source("BASE_202607.csv")
        output = self.root / "out/MENSAL/BASE_202608.csv"
        output.parent.mkdir(parents=True)
        output.write_bytes(b"Dados\n123\n")
        self.assertIn("sem propriedade", self.execute()["failures"][0]["error"])
        self.assertEqual(output.read_bytes(), b"Dados\n123\n")
        output.unlink()
        self.assertEqual(self.execute()["status"], "success")
        output.write_bytes(b"Atualizado\n123\n")
        result = self.execute()
        self.assertIn("alterada externamente", result["failures"][0]["error"])
        self.assertEqual(output.read_bytes(), b"Atualizado\n123\n")

    def test_missing_month_txt_preserves_logical_header_format(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job("txt-tunnel", source_path="in/Memoria.txt", have_mes_ref=True)
        self.cfg["metadata-builder"][0]["txt_formats"] = [
            {"file_pattern": "**/*.txt", "encoding": "cp1252", "delimiter": ";", "has_header": True}]
        header = '"Código";"Descrição\r\nlonga"\r\n'.encode("cp1252")
        self.source("Memoria_202607.txt").write_bytes(header + b"1;Anterior\r\n")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(Path(result["outputs"][0]).read_bytes(), 'Código|"Descrição\r\nlonga"\r\n'.encode("cp1252"))

    def test_global_mes_ref_mdb_with_date_after_period(self):
        job = self.add_job("mdb-to-csv", source_path="in/FIP_BRA_202608_30092026.mdb",
                           mes_ref_regex=r"^FIP_BRA_(?P<mes_ref>[0-9]{6})_[0-9]{8}$")
        self.source("FIP_BRA_202608_30092026.mdb", "mock")
        self.assertEqual(self.execute(mdb_backend=FakeMdb())["status"], "success")
        job["source_path"] = "in/FIP_BRA_{mes_ref}_????????.mdb"
        self.cfg["settings"]["mes_ref"] = "202609"
        self.source("FIP_BRA_202609_31102026.mdb", "mock")
        self.source("FIP_BRA_202609_invalido.mdb", "mock")
        result = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["found"], 1)
        self.assertEqual(self.read_csv(result["outputs"][0])[1][-2:], ["FIP_BRA_202609_31102026.mdb", "202609"])

    def test_global_mes_ref_txt_opt_in(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.cfg["metadata-builder"] = []
        self.add_job("txt-tunnel", source_path="in/Memoria.txt", have_mes_ref=True)
        selected = self.source("Memoria_202608.txt", "memória")
        self.source("Memoria_202607.txt", "anterior")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual([Path(p).name for p in result["outputs"]], [selected.name])
        self.assertEqual(Path(result["outputs"][0]).read_bytes(), selected.read_bytes())

    def test_space_separator_all_converters_with_missing_then_actual_month(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        backend = FakeMdb()
        for processor, name in [("csv-encoding-conversor", "Mov.csv"), ("xlsx-to-csv", "RVNE.xlsx"),
                                ("mdb-to-csv", "FIP.mdb"), ("txt-tunnel", "Memoria.txt")]:
            self.add_job(processor, id=name, source_path=f"in/{name}", prefix="BRA_",
                         have_mes_ref=True, mes_ref_separator=" ")
        for month in (" 202607", "_202608"):
            self.source(f"Mov{month}.csv")
            self.workbook(f"RVNE{month}.xlsx")
            self.source(f"FIP{month}.mdb", "mock")
            self.source(f"Memoria{month}.txt", "Coluna\nregistro\n")
        missing = self.execute(mdb_backend=backend)
        self.assertEqual(missing["status"], "success", missing["failures"])
        self.assertEqual(missing["found"], 0)
        self.assertEqual(len(missing["outputs"]), 6)
        for output in missing["outputs"]:
            self.assertIn("_202608", Path(output).name)
            self.assertEqual(len(self.read_csv(output)), 1)
        for file in missing["files"]:
            template = Path(file["header_template"])
            template.with_name(template.name.replace("202607", "202608")).write_bytes(template.read_bytes())
        actual = self.execute(mdb_backend=backend)
        self.assertEqual(actual["status"], "success", actual["failures"])
        self.assertEqual(actual["found"], 4)
        for output in map(Path, actual["outputs"]):
            if output.suffix == ".txt":
                self.assertEqual(output.read_bytes(), (self.root / "in/Memoria 202608.txt").read_bytes())
            else:
                self.assertEqual(self.read_csv(output)[1][-1], "202608")
        self.assertEqual(self.execute(mdb_backend=backend)["skipped"], 4)

    def test_literal_month_separator_and_legacy_default(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        for index, (separator, base) in enumerate([("[+]", "literal"), ("", "junto"), ("--", "duplo"),
                                                   (" ", "Antigo_202605"), ("_", "Normal")]):
            name = base.split("_")[0]
            self.add_job(id=f"job{index}", source_path=f"in/{base}.csv", mes_ref_separator=separator)
            self.source(f"{name}{separator}202607.csv")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual({Path(p).name for p in result["outputs"]}, {"literal202608.csv", "junto202608.csv",
                         "duplo202608.csv", "Antigo_202608.csv", "Normal_202608.csv"})
        self.assertEqual({row[1] for row in self.read_csv(self.root / "file_metadata.csv")[1:]},
                         {"literal.csv", "junto.csv", "duplo.csv", "Antigo.csv", "Normal.csv"})
        for file in result["files"]:
            old = Path(file["header_template"])
            old.with_name(old.name.replace("202607", "202608")).write_bytes(old.read_bytes())
        self.assertEqual(self.execute()["found"], 5)
        del self.cfg["csv-encoding-conversor"][-1]["mes_ref_separator"]
        self.assertEqual(self.execute()["skipped"], 5)

    def test_multi_root_catalog_handles_same_names_and_overlapping_roots(self):
        job = self.cfg["metadata-builder"][0]
        del job["source_path"]
        job.update(source_paths=["Mensal", "Mappings", "Mensal", "Mappings/Sub"])
        for folder in ["Mensal", "Mappings", "Mappings/Sub"]:
            path = self.root / folder
            path.mkdir()
            (path / "Base.csv").write_text("Codigo\n42\n", encoding="utf-8")
        job["overrides"] = [{"file_pattern": "Mappings/Base.csv", "columns": {"Codigo": {"type": "String"}}}]
        result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "success", result["failures"])
        self.assertEqual(result["metadata"][0]["files"], 3)
        rows = self.read_csv(self.root / "file_metadata.csv")[1:]
        self.assertCountEqual([(r[0], r[1], r[3]) for r in rows],
                              [("Mensal", "Base.csv", "Integer"), ("Mappings", "Base.csv", "String"),
                               ("Sub", "Base.csv", "Integer")])
        job.update(schema_name="Unico", recursive=False)
        (self.root / "Mensal/nested").mkdir()
        (self.root / "Mensal/nested/extra.csv").write_text("Extra\n1\n")
        self.assertEqual(self.execute()["metadata"][0]["files"], 3)
        self.assertEqual({r[0] for r in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"Unico"})

    def test_metadata_recognizes_external_monthly_filenames(self):
        root = self.root / "out"
        root.mkdir()
        for name in ("BRA_SINISTROS_ATUARIAL_202608.csv", "Memória 202607.txt", "Codigo_202613.csv"):
            (root / name).write_text("Valor\n42\n", encoding="utf-8")
        self.assertEqual(self.execute()["metadata"][0]["status"], "success")
        rows = self.read_csv(self.root / "file_metadata.csv")[1:]
        self.assertCountEqual([row[1] for row in rows], ["BRA_SINISTROS_ATUARIAL.csv", "Memoria.txt", "Codigo_202613.csv"])

    def test_empty_txt_catalog_has_header_and_unreadable_txt_preserves_previous_catalog(self):
        job = self.cfg["metadata-builder"][0]
        job.update(extensions=[".txt"], allow_empty=True, output_filename="txt_file_metadata.csv")
        self.add_job()
        self.source()
        self.assertEqual(self.execute()["status"], "success")
        catalog = self.root / "txt_file_metadata.csv"
        self.assertEqual(self.read_csv(catalog), [COLUMNS])

        txt = self.root / "out/MENSAL/Nota.txt"
        txt.write_text("Valor\n42\n", encoding="utf-8")
        self.assertEqual(self.execute()["status"], "success")
        previous = catalog.read_bytes()
        txt.write_bytes(b"")
        self.assertEqual(self.execute()["metadata"][0]["status"], "failed")
        self.assertEqual(catalog.read_bytes(), previous)

    def test_multi_root_partial_catalog_and_txt_format_from_second_root(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        job = self.cfg["metadata-builder"][0]
        del job["source_path"]
        job.update(source_paths=["Mensal", "Mappings"], recursive=False,
                   txt_formats=[{"file_pattern": "Mappings/*.txt", "encoding": "cp1252", "delimiter": "|",
                                 "has_header": False, "fields": ["Código", "Valor"]}])
        self.add_job(source_path="in/Mov.csv", final_path="Mensal")
        self.add_job(id="falha", source_path="in/Falha.csv", final_path="Mappings")
        self.add_job("txt-tunnel", id="mapeamento", source_path="in/Mapa.txt", final_path="Mappings",
                     have_mes_ref=True, mes_ref_separator=" ")
        self.source("Mov_202608.csv")
        self.source("Falha_202608.csv", "A;B\n1;2;3\n")
        self.source("Mapa 202607.txt", "101|X\n")
        (self.root / "Mensal").mkdir()
        (self.root / "Mensal/externo.csv").write_text("A\n99\n")
        result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "partial", result["failures"])
        self.assertEqual((self.root / "Mappings/Mapa_202608.txt").read_text(encoding="cp1252"), "Código|Valor\n")
        rows = self.read_csv(self.root / "file_metadata.csv")[1:]
        self.assertEqual({(r[0], r[1]) for r in rows}, {("Mensal", "Mov.csv"), ("Mappings", "Mapa.txt")})

    def test_metadata_source_paths_validation(self):
        job = self.cfg["metadata-builder"][0]
        for invalid in ["Mensal", [], [""], [None], ["Mensal", "Dados/*"]]:
            with self.subTest(invalid=invalid):
                job.pop("source_path", None)
                job["source_paths"] = invalid
                with self.assertRaises(ValueError):
                    self.execute()
        job.update(source_path="Mensal", source_paths=["Mappings"])
        with self.assertRaisesRegex(ValueError, "source_paths"):
            self.execute()

    def test_multi_root_missing_folder_preserves_previous_catalog(self):
        job = self.cfg["metadata-builder"][0]
        del job["source_path"]
        job["source_paths"] = ["Mensal", "Mappings"]
        for folder in job["source_paths"]:
            (self.root / folder).mkdir()
            (self.root / folder / "Dados.csv").write_bytes(b"A\nX\n")
        self.assertEqual(self.execute()["metadata"][0]["status"], "success")
        catalog = self.root / "file_metadata.csv"
        previous = catalog.read_bytes()
        (self.root / "Mappings").rename(self.root / "Mappings-arquivo")
        result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "failed")
        self.assertIn("Mappings", result["metadata"][0]["error"])
        self.assertEqual(catalog.read_bytes(), previous)
        self.assertFalse((self.root / "Mappings").exists())

    def test_month_separator_applies_to_globs_directories_and_regex(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.cfg["metadata-builder"] = []
        for folder in ["pastas", "glob", "regex"]:
            (self.root / "in" / folder).mkdir()
        for folder, pattern in [("pastas", "pastas"), ("glob", "glob/BASE*.csv")]:
            self.add_job(id=folder, source_path=f"in/{pattern}", prefix=folder, mes_ref_separator=" ")
            for suffix in [" 202608", "_202608", " 202607", " 202613"]:
                self.source(f"{folder}/BASE{suffix}.csv")
        self.add_job(id="regex", source_path="in/regex/FIP {mes_ref}_????????.csv", mes_ref_separator=" ",
                     mes_ref_regex=r"^FIP (?P<mes_ref>[0-9]{6})_[0-9]{8}$")
        self.source("regex/FIP 202608_30092026.csv")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["found"], 3)
        self.assertEqual({Path(p).name for p in result["outputs"]}, {"pastasBASE_202608.csv", "globBASE_202608.csv",
                                                                    "FIP_202608_30092026.csv"})

    def test_reserved_columns_reused_and_reordered(self):
        self.add_job()
        self.source(content="nome_arquivo;mes_ref;A\nBASE_202601.csv;202601;001\n")
        self.assertEqual(self.execute()["status"], "success")
        self.assertEqual(self.read_csv(self.root / "out/MENSAL/BASE_202601.csv")[0], ["A", "nome_arquivo", "mes_ref"])

    def test_active_control_columns_accept_case_variants_and_check_values(self):
        self.add_job()
        path = self.source(content="MES REF;A;Nome_Arquivo\n202601;001;BASE_202601.csv\n")
        first = self.execute()
        self.assertEqual(first["status"], "success", first["failures"])
        output = first["files"][0]["outputs"][0]
        expected = [["A", "nome_arquivo", "mes_ref"], ["001", path.name, "202601"]]
        self.assertEqual(self.read_csv(output["path"]), expected)
        self.assertIn({"ordinal": 1, "original": "MES REF", "normalized": "mes_ref"}, output["header_mapping"])
        self.source(content="MES_REF;A\n202512;2\n")
        self.assertIn("Conflito na coluna reservada mes_ref", self.execute()["failures"][0]["error"])
        self.source(content="MES_REF;Mes_Ref\n202601;202601\n")
        self.assertIn("Coluna reservada duplicada", self.execute()["failures"][0]["error"])
        self.assertEqual(self.read_csv(output["path"]), expected)

    def test_ptax_mes_ref_is_a_business_column(self):
        self.add_job("xlsx-to-csv", source_path="in/BASE_PTAX.xlsx", have_mes_ref=False)
        self.workbook("BASE_PTAX.xlsx", {"PTAX": [["MES_REF", "Taxa"], ["202312", "4.70"], ["202401", "4.75"]]})
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(self.read_csv(result["outputs"][0]), [
            ["MES_REF", "Taxa", "nome_arquivo"], ["202312", "4.70", "BASE_PTAX.xlsx"], ["202401", "4.75", "BASE_PTAX.xlsx"]])

    def test_reserved_conflicts(self):
        self.add_job()
        self.source(content="nome_arquivo;A\noutro.csv;001\n")
        self.assertEqual(self.execute()["status"], "failed")
        self.assertNotIn("last_success", next(iter(self.history().values())))

    def test_reserved_duplicates(self):
        self.add_job()
        self.source(content="mes ref;mes_ref\n202601;202601\n")
        self.assertEqual(self.execute()["status"], "failed")

    def test_history_skip_then_mtime_config_missing_output(self):
        job = self.add_job()
        source = self.source()
        first = self.execute()
        self.assertEqual(first["first_processed"], 1)
        self.assertEqual(self.execute()["skipped"], 1)
        st = source.stat()
        os.utime(source, ns=(st.st_atime_ns, st.st_mtime_ns + 123456700))
        changed = self.execute()
        self.assertEqual(changed["reprocessed"], 1)
        self.assertIn("modificação", changed["files"][0]["reason"])
        job["encoding"] = "latin-1"
        configured = self.execute()
        self.assertEqual(configured["reprocessed"], 1)
        self.assertIn("configuração", configured["files"][0]["reason"])
        Path(configured["outputs"][0]).unlink()
        missing = self.execute()
        self.assertEqual(missing["reprocessed"], 1)
        self.assertEqual(missing["files"][0]["reason"], "saída ausente")

    def test_processor_version_invalidates(self):
        self.add_job()
        self.source()
        self.execute()
        with patch.dict("pre_ingesta.common.PROCESSOR_VERSIONS", {"csv-encoding-conversor": "next"}):
            self.assertEqual(self.execute()["reprocessed"], 1)

    def test_comma_input_previously_parsed_as_one_column_is_reprocessed(self):
        job = self.add_job(delimiter=";")
        self.source(content="Unidade de Negócio,Ledger,Ano Fiscal,Conta Alterna,Product,Descrição Conta,Saldo Inicial,Débito,Credito,Saldo Mensal (Período),Saldo Cumulativo (até Período),Currency\n001,NA,2026,0001,0002,Conta,123.45,0,0,123.45,123.45,BRL\n")
        wrong = self.execute()
        self.assertEqual(len(self.read_csv(wrong["outputs"][0])[0]), 3)
        job["delimiter"] = ","
        fixed = self.execute()
        self.assertEqual(fixed["reprocessed"], 1)
        rows = self.read_csv(fixed["outputs"][0])
        self.assertEqual(len(rows[0]), 14)
        self.assertEqual(rows[1][:5], ["001", "NA", "2026", "0001", "0002"])

    def test_configuration_change_selection_preserves_and_reactivates_outputs(self):
        job = self.add_job("xlsx-to-csv")
        self.workbook()
        self.execute()
        stale = self.root / "out/MENSAL/SINISTROS_202602.csv"
        original = stale.read_bytes()
        job["tabs"] = ["PREMIOS"]
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["reprocessed"], 1)
        self.assertEqual(stale.read_bytes(), original)
        self.assertIn("SINISTROS_202602.csv", Path(result["log_file"]).read_text(encoding="utf-8"))
        self.assertEqual(self.execute()["metadata"][0]["files"], 1)
        job["tabs"] = ["*"]
        restored = self.execute()
        self.assertEqual(restored["status"], "success", restored["failures"])
        self.assertEqual(restored["metadata"][0]["files"], 2)

    def test_mapping_changes_do_not_force_partial_or_empty_catalog_failure(self):
        self.cfg["settings"].update(mes_ref="202608", continue_on_error=False)
        job = self.add_job("xlsx-to-csv", source_path="in/Mapa.xlsx", have_mes_ref=False,
                           final_path="out/Mappings", tabs=["SUBSCRICAO", "FATOR"])
        txt = self.add_job("txt-tunnel", id="segurado", source_path="in/Mapa.txt", have_mes_ref=True)
        self.cfg["metadata-builder"] = [
            {"id": ext, "source_paths": ["out/MENSAL", "out/Mappings"], "final_path": ".",
             "extensions": ["." + ext], "allow_empty": True, "output_filename": ext + "_metadata.csv"}
            for ext in ("csv", "txt")]
        self.workbook("Mapa.xlsx", {name: [["Valor"], [1]] for name in ("SUBSCRICAO", "FATOR", "CREDITO")})
        self.source("Mapa_202608.txt", "ID|Nome\n1|Teste\n")
        first = self.execute()
        self.assertEqual(first["status"], "success", first["failures"])
        original = {Path(p): Path(p).read_bytes() for p in first["outputs"]}
        (self.root / "out/Mappings/externo.csv").write_bytes(b"A\n42\n")
        self.cfg["settings"]["mes_ref"] = "202609"
        job.update(prefix="FIP_", tabs=["SUBSCRICAO", "CREDITO"])
        self.cfg["txt-tunnel"].remove(txt)
        for _ in range(2):
            result = self.execute()
            self.assertEqual(result["status"], "success", result["failures"])
            self.assertEqual([(m["status"], m["files"]) for m in result["metadata"]],
                             [("success", 3), ("success", 0)])
            self.assertEqual({r[1] for r in self.read_csv(self.root / "csv_metadata.csv")[1:]},
                             {"FIP_SUBSCRICAO.csv", "FIP_CREDITO.csv", "externo.csv"})
            self.assertEqual(self.read_csv(self.root / "txt_metadata.csv"), [COLUMNS])
            self.assertEqual({p: p.read_bytes() for p in original}, original)
        self.cfg["txt-tunnel"].append(txt)
        self.cfg["settings"]["mes_ref"] = "202608"
        self.assertEqual(self.execute()["metadata"][1]["files"], 1)

    def test_moved_source_same_job_and_month_republishes_verified_target(self):
        self.cfg["settings"]["mes_ref"] = "202609"
        job = self.add_job("txt-tunnel", source_path="in/Mapa.txt", have_mes_ref=True)
        source = self.source("Mapa_202609.txt", "Codigo|Nome\n1|A\n")
        target = Path(self.execute()["outputs"][0])
        (self.root / "in/novo").mkdir()
        moved = source.rename(self.root / "in/novo" / source.name)
        moved.write_bytes(b"Codigo|Nome\n2|B\n")
        job["source_path"] = "in/novo/Mapa.txt"
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(target.read_bytes(), moved.read_bytes())
        self.assertEqual(result["metadata"][0]["files"], 1)
        self.assertEqual(self.execute()["skipped"], 1)

    def test_rollover_keeps_only_still_selected_tabs_from_previous_month(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        job = self.add_job("xlsx-to-csv", source_path="in/Mapa.xlsx")
        self.workbook("Mapa_202608.xlsx")
        self.workbook("Mapa_202609.xlsx")
        self.assertEqual(self.execute()["metadata"][0]["files"], 2)
        self.cfg["settings"]["mes_ref"] = "202609"
        job["tabs"] = ["PREMIOS"]
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["metadata"][0]["files"], 2)
        self.assertEqual({r[1] for r in self.read_csv(self.root / "file_metadata.csv")[1:]}, {"PREMIOS.csv"})
        self.assertTrue((self.root / "out/MENSAL/SINISTROS_202608.csv").is_file())

    def test_changed_path_cannot_claim_an_edited_output(self):
        job = self.add_job(source_path="in/BASE_202601.csv")
        source = self.source()
        target = Path(self.execute()["outputs"][0])
        target.write_bytes(b"alterado externamente")
        (self.root / "nova").mkdir()
        job["source_path"] = str(source.rename(self.root / "nova" / source.name))
        result = self.execute()
        self.assertIn("alterada externamente", result["failures"][0]["error"])
        self.assertEqual(target.read_bytes(), b"alterado externamente")

    def test_removing_last_job_only_logs_and_allows_empty_catalog(self):
        self.add_job()
        self.source()
        self.cfg["metadata-builder"][0]["allow_empty"] = True
        target = Path(self.execute()["outputs"][0])
        self.cfg["csv-encoding-conversor"].clear()
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(result["warnings"], [])
        self.assertTrue(target.is_file())
        self.assertEqual(self.read_csv(self.root / "file_metadata.csv"), [COLUMNS])

    def test_csv_failure_does_not_block_txt_catalog_in_same_folder(self):
        self.add_job()
        self.source(content="A;B\n1;2;3\n")
        self.cfg["metadata-builder"] = [
            {"id": "txt", "source_path": "out", "final_path": ".", "extensions": [".txt"],
             "output_filename": "txt_metadata.csv", "allow_empty": True}]
        result = self.execute()
        self.assertEqual([f["stage"] for f in result["failures"]], ["convert"])
        self.assertEqual(result["metadata"][0]["status"], "success")
        self.assertEqual(self.read_csv(self.root / "txt_metadata.csv"), [COLUMNS])
        (self.root / "out/MENSAL/externo.txt").write_bytes(b"ID|Valor\n2|abc\n")
        result = self.execute()
        self.assertEqual(result["metadata"][0]["files"], 1)

    def test_xlsx_selection_and_star(self):
        job = self.add_job("xlsx-to-csv", tabs=["PREMIOS"])
        self.workbook()
        result = self.execute()
        self.assertEqual(result["status"], "success")
        self.assertEqual(len(result["outputs"]), 1)
        self.assertEqual(self.read_csv(result["outputs"][0])[1], ["001", "NA", "BASE_202602.xlsx", "202602"])
        job["tabs"] = "*"
        result = self.execute()
        self.assertEqual(len(result["outputs"]), 2)
        success = next(iter(self.history().values()))["last_success"]
        self.assertEqual({o["selector"] for o in success["outputs"]}, {"PREMIOS", "SINISTROS"})

    def test_xlsx_missing_sheet(self):
        self.add_job("xlsx-to-csv", tabs=["INEXISTENTE"])
        self.workbook()
        result = self.execute()
        self.assertIn("inexistentes", result["failures"][0]["error"])
        self.assertNotIn("last_success", next(iter(self.history().values())))

    def test_xlsx_values_beyond_header(self):
        self.add_job("xlsx-to-csv", tabs=["RVNE"], column_formats={"Codigo": "0000"})
        self.workbook(sheets={"RVNE": [["Codigo"], [12], [], ["001", 1, 'valor, "extra"'],
                                       [0, True, "NULL"]], "Ignorada": [["A"], ["=1/0"]]})
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(len(result["outputs"]), 1)
        rows = self.read_csv(result["outputs"][0])
        self.assertEqual(rows[0], ["Codigo", "coluna_2", "coluna_3", "nome_arquivo", "mes_ref"])
        self.assertEqual([row[:3] for row in rows[1:]],
                         [["0012", "", ""], ["001", "1", 'valor, "extra"'], ["0000", "true", "NULL"]])
        self.assertEqual(rows[-1][3:], ["BASE_202602.xlsx", "202602"])

    def test_xlsx_empty_header_only(self):
        self.add_job("xlsx-to-csv")
        self.workbook(sheets={"VAZIA": [["A", "B"]]})
        result = self.execute()
        self.assertEqual(result["status"], "success")
        self.assertEqual(len(self.read_csv(result["outputs"][0])), 1)

    def test_xlsx_no_usable_header(self):
        self.add_job("xlsx-to-csv")
        self.workbook(sheets={"VAZIA": []})
        self.assertEqual(self.execute()["status"], "failed")

    def test_xlsx_filename_collision(self):
        self.add_job("xlsx-to-csv")
        self.workbook(sheets={"A<B": [["a"]], "A>B": [["b"]]})
        result = self.execute()
        self.assertIn("Colisão", result["failures"][0]["error"])

    def test_xlsx_formula_reject_and_missing_cache(self):
        job = self.add_job("xlsx-to-csv")
        self.workbook(sheets={"BASE": [["Valor"], ["=1+1"]]})
        result = self.execute()
        self.assertIn("Fórmula", result["failures"][0]["error"])
        job["formula_policy"] = "cached"
        result = self.execute()
        self.assertIn("cache", result["failures"][0]["error"])

    def test_xlsx_exports_saved_formula_result_including_zero(self):
        self.add_job("xlsx-to-csv", formula_policy="cached")
        book = self.workbook(sheets={"CMR": [["Codigo", "Saldo"], ["001", "=1-1"], ["002", "=1+2"]]})
        cached = self.root / "cached.xlsx"
        with zipfile.ZipFile(book) as original, zipfile.ZipFile(cached, "w") as updated:
            for item in original.infolist():
                data = original.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    data = data.replace(b"<f>1-1</f><v></v>", b"<f>1-1</f><v>0</v>")
                    data = data.replace(b"<f>1+2</f><v></v>", b"<f>1+2</f><v>3</v>")
                updated.writestr(item, data)
        cached.replace(book)
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual([row[:2] for row in self.read_csv(result["outputs"][0])[1:]], [["001", "0"], ["002", "3"]])

    def test_xlsx_cached_or_blank_publishes_all_sheets_and_reports_cells(self):
        job = self.add_job("xlsx-to-csv", formula_policy="cached", have_mes_ref=False,
                           column_formats={"Codigo": "0000"})
        book = self.workbook(sheets={
            "Mapping_Balancesheet": [["Codigo", "Erro", "Saldo", "Ativo", "Texto"],
                                     [12, "=1/0", "=1-1", False, "NA"], ["003", "#N/A", 1.5, True, "NULL"]],
            "CAT_LOSSES": [["Codigo"] + [f"Campo{i}" for i in range(2, 10)]] + [[]] * 519
                          + [["001"] + [None] * 7 + ["=1+2"]],
            "OUTLIERS": [["Codigo"], [0]],
        })
        cached = self.root / "cached.xlsx"
        with zipfile.ZipFile(book) as original, zipfile.ZipFile(cached, "w") as updated:
            for item in original.infolist():
                data = original.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    data = data.replace(b'<c r="B2"><f>1/0</f><v></v>', b'<c r="B2" t="e"><f>1/0</f><v>#DIV/0!</v>')
                    data = data.replace(b"<f>1-1</f><v></v>", b"<f>1-1</f><v>0</v>")
                updated.writestr(item, data)
        cached.replace(book)
        self.assertEqual(self.execute()["status"], "failed")
        job["formula_policy"] = "cached_or_blank"
        result = self.execute()
        self.assertEqual(result["status"], "warning", result["failures"])
        self.assertEqual(result["metadata"][0]["status"], "success")
        self.assertEqual(len(result["warnings"]), 2)
        self.assertIn("CAT_LOSSES!I521", " ".join(result["warnings"]))
        outputs = result["files"][0]["outputs"]
        by_sheet = {output["selector"]: output for output in outputs}
        first, second, third = by_sheet["Mapping_Balancesheet"], by_sheet["CAT_LOSSES"], by_sheet["OUTLIERS"]
        self.assertEqual(self.read_csv(first["path"])[1:], [
            ["0012", "", "0", "false", "NA", book.name], ["003", "", "1.5", "true", "NULL", book.name]])
        self.assertEqual(first["excel_issues"], {"cell_errors": {"count": 2, "examples": [
            "Mapping_Balancesheet!B2", "Mapping_Balancesheet!B3"]}})
        self.assertEqual(self.read_csv(second["path"])[1:], [["001"] + [""] * 8 + [book.name]])
        self.assertEqual(second["excel_issues"]["missing_cache"]["count"], 1)
        self.assertNotIn("excel_issues", third)
        self.assertEqual(self.read_csv(third["path"])[1], ["0000", book.name])
        self.assertEqual(next(iter(self.history().values()))["last_success"]["outputs"], outputs)
        self.assertEqual(self.execute()["skipped"], 1)

    def test_xlsx_cached_or_blank_limits_examples_and_reprocesses_corrections(self):
        self.add_job("xlsx-to-csv", formula_policy="cached_or_blank")
        self.workbook(sheets={"BASE": [["Codigo", "Valor"]] + [[i, "=1/0"] for i in range(10)] + [["", "=1/0"]]})
        result = self.execute()
        output = result["files"][0]["outputs"][0]
        self.assertEqual(output["record_count"], 10)
        self.assertEqual(output["excel_issues"]["missing_cache"],
                         {"count": 11, "examples": [f"BASE!B{i}" for i in range(2, 7)]})
        self.workbook(sheets={"BASE": [["Codigo", "Valor"], [1, 42]]})
        fixed = self.execute()
        self.assertEqual(fixed["status"], "success", fixed["failures"])
        self.assertEqual(fixed["reprocessed"], 1)
        self.assertEqual(self.read_csv(output["path"])[1][:2], ["1", "42"])

    def test_xlsx_cached_or_blank_still_rejects_invalid_headers(self):
        self.add_job("xlsx-to-csv", formula_policy="cached_or_blank")
        for header in ("#REF!", "=1+1"):
            with self.subTest(header=header):
                self.workbook(sheets={"BASE": [[header], ["001"]]})
                result = self.execute()
                self.assertIn("BASE!A1", result["failures"][0]["error"])
                self.assertEqual(result["outputs"], [])

    def test_xlsx_explicit_identifier_format(self):
        self.add_job("xlsx-to-csv", column_formats={"Codigo": "00000"})
        self.workbook(sheets={"BASE": [["Codigo", "Texto"], [12, "NULL"]]})
        result = self.execute()
        self.assertEqual(self.read_csv(result["outputs"][0])[1][:2], ["00012", "NULL"])

    def test_xls_clear_error(self):
        self.add_job("xlsx-to-csv")
        self.source("BASE_202601.xls", "fake")
        self.assertIn(".xls não suportado", self.execute()["failures"][0]["error"])

    def test_xlsx_failure_in_second_sheet_no_publication(self):
        self.add_job("xlsx-to-csv")
        self.workbook(sheets={"A": [["Good"], ["ok"]], "B": [["nome_arquivo"], ["wrong.xlsx"]]})
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertFalse(list((self.root / "out").rglob("*.csv")))
        self.assertNotIn("last_success", next(iter(self.history().values())))

    def test_normalized_names_migrate_prior_output_and_keep_original_source(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/Fluxo Mov. #@,Congênere.csv", prefix="BRA_", mes_ref_separator=" ")
        source = self.source("Fluxo Mov. #@,Congênere 202608.csv")
        with patch("pre_ingesta.converters.output_filename", side_effect=lambda stem, ext: stem + ext):
            old = Path(self.execute()["outputs"][0])
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        output = Path(result["outputs"][0])
        self.assertEqual(output.name, "BRA_Fluxo_Mov_Congenere_202608.csv")
        self.assertEqual(self.read_csv(output)[1][-2:], [source.name, "202608"])
        self.assertTrue(old.is_file())
        self.assertEqual(self.execute()["skipped"], 1)
        catalog = self.read_csv(self.root / "file_metadata.csv")
        self.assertEqual([r[1] for r in catalog[1:]], ["BRA_Fluxo_Mov_Congenere.csv"] * 5)

    def test_normalization_blocks_colliding_destinations(self):
        self.add_job(have_mes_ref=False)
        self.source("Base #1.csv")
        self.source("Base @1.csv")
        result = self.execute()
        self.assertIn("Colisão", result["failures"][0]["error"])
        self.assertFalse((self.root / "out/MENSAL/Base_1.csv").exists())

    def test_txt_pipe_preserves_quotes_and_removes_only_extra_delimiters(self):
        self.add_job("txt-tunnel")
        original = b'ID|Nome|Valor|\r\n001|"A|B"|42|\r\n002||15||\n003|"D"||\n004|E|0'
        (self.root / "in/Preços, #1.txt").write_bytes(original)
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        output = Path(result["outputs"][0])
        self.assertEqual(output.name, "Precos_1.txt")
        self.assertEqual(output.read_bytes(), b'ID|Nome|Valor\r\n001|"A|B"|42\r\n002||15\n003|"D"|""\n004|E|0')
        catalog = self.read_csv(self.root / "file_metadata.csv")
        self.assertEqual([r[1:3] for r in catalog[1:]],
                         [["Precos_1.txt", "ID"], ["Precos_1.txt", "Nome"], ["Precos_1.txt", "Valor"]])

    def test_txt_detects_delimiter_and_preserves_quoted_data(self):
        self.add_job("txt-tunnel")
        for index, sep in enumerate([";", ",", "\t"]):
            name = self.root / f"in/base{index}.txt"
            name.write_bytes(f'ID{sep}Texto{sep}Valor\n1{sep}"á{sep}b|c"{sep}"1,25"\n'.encode("utf-8-sig"))
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(len(result["outputs"]), 3)
        for output, sep in zip(sorted(result["outputs"]), [";", ",", "\t"]):
            self.assertEqual(Path(output).read_bytes(), f'ID|Texto|Valor\n1|"á{sep}b|c"|1,25\n'.encode("utf-8-sig"))

    def test_txt_converts_configured_delimiter_and_preserves_encoding(self):
        self.add_job("txt-tunnel")
        raw = b'COD;TEXTO\r\n001;A\xe7\xe3o\r\n'
        (self.root / "in/text.txt").write_bytes(raw)
        self.cfg["metadata-builder"][0]["txt_formats"] = [{"file_pattern": "**/*.txt", "encoding": "windows-1252", "delimiter": ";", "has_header": True}]
        result = self.execute()
        self.assertEqual(result["status"], "success")
        self.assertEqual(Path(result["outputs"][0]).read_bytes(), raw.replace(b";", b"|"))
        self.assertEqual([r[2] for r in self.read_csv(self.root / "file_metadata.csv")[1:]], ["COD", "TEXTO"])
        self.assertEqual(self.execute()["skipped"], 1)

    def test_txt_autodetect_single_column_header_only(self):
        self.add_job("txt-tunnel")
        (self.root / "in/raw.txt").write_bytes(b"opaque content")
        target = self.root / "file_metadata.csv"
        result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "success")
        self.assertEqual(self.read_csv(target)[1], ["MENSAL", "raw.txt", "opaque_content", "String", "1", "0"])

    def test_txt_explicit_fields_without_header(self):
        self.add_job("txt-tunnel")
        (self.root / "in/raw.txt").write_bytes(b"001|abc\n002|\n")
        self.cfg["metadata-builder"][0]["txt_formats"] = [{"file_pattern": "**/*.txt", "encoding": "utf-8", "delimiter": "|", "has_header": False, "fields": ["COD", "Texto"]}]
        self.assertEqual(self.execute()["status"], "success")
        rows = self.read_csv(self.root / "file_metadata.csv")
        self.assertEqual(rows[-1][-1], "1")

    def test_recursive_metadata_all_unchanged_and_root(self):
        self.add_job()
        self.source()
        mapping = self.root / "out/MAPPINGS/nested"
        mapping.mkdir(parents=True)
        (mapping / "mapping.csv").write_text("Code,Flag,Date\n001,0,2026-01-01\n002,1,2026-01-02\n", encoding="utf-8")
        (self.root / "out/root.csv").write_text("A\nfoo\n", encoding="utf-8")
        self.execute()
        before = (self.root / "file_metadata.csv").read_bytes()
        self.assertEqual(self.execute()["skipped"], 1)
        self.assertEqual((self.root / "file_metadata.csv").read_bytes(), before)
        rows = self.read_csv(self.root / "file_metadata.csv")
        self.assertEqual(rows[0], COLUMNS)
        self.assertIn(["MAPPINGS/nested", "mapping.csv", "Code", "Integer", "1", "0"], rows)
        self.assertIn(["MAPPINGS/nested", "mapping.csv", "Flag", "Boolean", "2", "0"], rows)
        self.assertIn([".", "root.csv", "A", "String", "1", "0"], rows)
        self.assertTrue(any(row[2:4] == ["mes_ref", "String"] for row in rows[1:]))

    def test_metadata_full_scan_nullable_and_overrides(self):
        self.add_job()
        self.source(content="Codigo;Valor\n001;1\n002;2\n003;\n")
        self.cfg["metadata-builder"][0]["overrides"] = [{"file_pattern": "**/BASE*.csv", "columns": {"Valor": {"type": "String", "nullable": True}}}]
        self.assertEqual(self.execute()["status"], "success")
        self.assertTrue(any(row[2:] == ["Valor", "String", "2", "1"] for row in self.read_csv(self.root / "file_metadata.csv")))

    def test_metadata_override_invalid_blocks_publication(self):
        self.add_job()
        self.source()
        self.cfg["metadata-builder"][0]["overrides"] = [{"file_pattern": "**/*.csv", "columns": {"Codigo": {"type": "Integer"}}}]
        self.assertEqual(self.execute()["metadata"][0]["status"], "failed")

    def test_metadata_rejects_fields_that_require_quotes(self):
        self.add_job()
        self.source()
        self.assertEqual(self.execute()["status"], "success")
        catalog = self.root / "file_metadata.csv"
        previous = catalog.read_bytes()
        for name in ("Base,Mensal", 'Base"Mensal', "Base\nMensal", "Base\rMensal"):
            with self.subTest(name=name):
                self.cfg["metadata-builder"][0]["schema_name"] = name
                result = self.execute()
                self.assertEqual(result["metadata"][0]["status"], "failed")
                self.assertIn("sem aspas", result["failures"][0]["error"])
                self.assertEqual(catalog.read_bytes(), previous)

    def test_metadata_notebook_detection_and_configured_output(self):
        job = self.cfg["metadata-builder"][0]
        job.update(source_path="Mensal", final_path="catalogo", output_filename="fechamento.csv",
                   schema_name="Mensal", recursive=False, extensions=[".txt"], output_encoding="utf-8-sig")
        root = self.root / "Mensal"
        (root / "sub").mkdir(parents=True)
        (root / "sub/ignorado.txt").write_text("A\n1\n")
        (root / "ignorado.csv").write_text("A\n1\n")
        (root / "memoria.TXT").write_bytes(
            'Descrição/A;Ativo?;Montante (R$);Dia;Código\r\n'
            'ação;0;1,50;2026-08-01;001\r\n'
            ';1;2,75;2026-08-31;002\r\n'.encode("cp1252"))
        with patch("pre_ingesta.metadata.CHUNK_ROWS", 1):
            result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "success", result["failures"])
        output = self.root / "catalogo/fechamento.csv"
        self.assertTrue(output.read_bytes().startswith(b"\xef\xbb\xbf"))
        with output.open(encoding="utf-8-sig", newline="") as stream:
            rows = list(csv.reader(stream))
        self.assertEqual(rows[0], COLUMNS)
        self.assertTrue(all(row[:2] == ["Mensal", "memoria.TXT"] for row in rows[1:]))
        self.assertEqual([row[2:] for row in rows[1:]], [
            ["DescricaoA", "String", "1", "1"], ["Ativo", "Boolean", "2", "0"],
            ["Montante_R", "Float", "3", "0"], ["Dia", "DateTime", "4", "0"],
            ["Codigo", "Integer", "5", "0"]])

    def test_metadata_partial_excludes_unconfirmed_publication(self):
        self.add_job(source_path="in/BASE_202601.csv")
        self.source()
        self.assertEqual(self.execute()["status"], "success")
        self.add_job(id="balancete_bre", source_path="in/BRE_202601.csv")
        self.source("BRE_202601.csv")
        self.add_job("txt-tunnel", id="memoria", source_path="in/nota.txt")
        self.source("nota.txt", "Nome;Valor\nnota;3\n")
        self.add_job("xlsx-to-csv", id="rvne", source_path="in/*.xlsx")
        self.workbook(sheets={"RVNE": [["Valor"], ["=1+1"]]})
        self.add_job("mdb-to-csv", id="fip", source_path="in/*.mdb")
        self.source("FIP_202603.mdb", "mock")
        out = self.root / "out/MENSAL"
        (out / "externo.csv").write_text("A\n1\n")
        real_replace = os.replace

        def fail_second_table(source, target):
            if Path(target).name == "MOV_RAMOS_202603.csv":
                raise PermissionError("publicação interrompida")
            return real_replace(source, target)

        with patch("pre_ingesta.orchestrator.os.replace", side_effect=fail_second_table):
            result = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(result["status"], "failed")
        self.assertEqual(result["skipped"], 1)
        self.assertTrue((out / "GRUPO_RAMOS_202603.csv").exists())
        meta = result["metadata"][0]
        self.assertEqual((meta["status"], meta["files"]), ("partial", 3), result["failures"])
        self.assertEqual({row[1] for row in self.read_csv(meta["path"])[1:]},
                         {"BASE.csv", "BRE.csv", "nota.txt"})
        recovered = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(recovered["metadata"][0]["status"], "partial")
        self.assertEqual(recovered["metadata"][0]["files"], 5)
        self.workbook(sheets={"RVNE": [["Valor"], [2]]})
        complete = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(complete["status"], "success", complete["failures"])
        self.assertEqual(complete["metadata"][0]["status"], "success")
        self.assertEqual(complete["metadata"][0]["files"], 7)

    def test_failure_preserves_previous_output_and_success(self):
        self.add_job()
        source = self.source()
        self.execute()
        target = self.root / "out/MENSAL/BASE_202601.csv"
        old, old_metadata = target.read_bytes(), (self.root / "file_metadata.csv").read_bytes()
        success = next(iter(self.history().values()))["last_success"]
        source.write_bytes(b"A;B\n1;2;3\n")
        self.assertEqual(self.execute()["status"], "failed")
        self.assertEqual(target.read_bytes(), old)
        self.assertEqual((self.root / "file_metadata.csv").read_bytes(), old_metadata)
        entry = next(iter(self.history().values()))
        self.assertEqual(entry["last_success"], success)
        self.assertEqual(entry["last_attempt"]["status"], "failed")
        self.assertEqual(self.execute()["status"], "failed")

    def test_decode_error_not_suppressed(self):
        self.add_job(encoding="utf-8")
        self.source()
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertIn("decode", result["failures"][0]["error"])

    def test_auto_encoding_preserves_accents_bom_and_legacy_bytes(self):
        self.add_job(encoding="auto")
        data = "Código;Descrição\n001;Água e proteção\n"
        for enc, identified in [("utf-8", "utf-8"), ("utf-8-sig", "utf-8-sig"),
                                ("utf-16", "utf-16"), ("cp1252", "windows-1252")]:
            with self.subTest(enc=enc):
                self.source().write_bytes(data.encode(enc))
                result = self.execute()
                self.assertEqual(result["status"], "success", result["failures"])
                self.assertEqual(result["files"][0]["outputs"][0]["source_encoding"], identified)
                self.assertEqual(self.read_csv(result["outputs"][0])[1][:2], ["001", "Água e proteção"])
        # Falha de UTF-8 após vários blocos e linhas já escritas em staging.
        self.source().write_bytes(b"ID;Texto\n" + b"001;ABC\n" * 4000 + b'002;"\x93A\x94 \x80\x81\nB"\n')
        legacy = self.execute()
        self.assertEqual(legacy["status"], "warning", legacy["failures"])
        self.assertEqual(legacy["files"][0]["outputs"][0]["unmapped_bytes"], {"0x81": 1})
        rows = self.read_csv(legacy["outputs"][0])
        self.assertEqual(len(rows), 4002)
        self.assertEqual(rows[-1][:2], ["002", "“A” €\x81\nB"])

    def test_auto_encoding_monthly_template_uses_only_header(self):
        self.cfg["settings"]["mes_ref"] = "202608"
        self.add_job(source_path="in/Base.csv", encoding="auto")
        self.source("Base_202607.csv").write_bytes("Código;Descrição\n".encode("cp1252") + b"antigo;\x81\n")
        result = self.execute()
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual(self.read_csv(result["outputs"][0]), [["Codigo", "Descricao", "nome_arquivo", "mes_ref"]])

    def test_malformed_quote_rejected(self):
        self.add_job()
        self.source(content='A;B\n"not closed;xx\n')
        self.assertEqual(self.execute()["status"], "failed")

    def test_source_changed_during_read(self):
        self.add_job()
        source = self.source()
        from pre_ingesta.converters import prepare as real_prepare

        def changed(*args, **kwargs):
            output = real_prepare(*args, **kwargs)
            source.write_bytes(source.read_bytes() + b"002;NA;0\n")
            return output

        with patch("pre_ingesta.orchestrator.prepare", side_effect=changed):
            result = self.execute()
        self.assertIn("alterada durante", result["failures"][0]["error"])
        self.assertFalse(list((self.root / "out").rglob("*.csv")))

    def test_publish_failure_recovery_and_retry(self):
        self.add_job("xlsx-to-csv")
        self.workbook()
        from pre_ingesta.orchestrator import os as orch_os
        original_replace = orch_os.replace

        def broken_replace(src, dst):
            if Path(dst).name == "SINISTROS_202602.csv":
                raise OSError("simulated publication failure")
            return original_replace(src, dst)

        with patch("pre_ingesta.orchestrator.os.replace", side_effect=broken_replace):
            result = self.execute()
        self.assertEqual(result["status"], "failed")
        entry = next(iter(self.history().values()))
        self.assertNotIn("last_success", entry)
        self.assertTrue(entry["pending_publication"])
        self.assertTrue(list((self.root / "out").rglob("recovery.json")))
        result = self.execute()
        self.assertEqual(result["status"], "success")
        self.assertNotIn("pending_publication", next(iter(self.history().values())))

    def test_overlapping_jobs_detected_before_publication(self):
        self.add_job()
        self.add_job(id="second", final_path="out/OTHER")
        self.source()
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertFalse(list((self.root / "out").rglob("*.csv")))

    def test_different_sources_same_destination(self):
        self.add_job(source_path="in/*.csv")
        self.add_job(id="second", source_path="other/*.csv")
        source = self.source()
        (self.root / "other").mkdir()
        (self.root / "other" / source.name).write_bytes(source.read_bytes())
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertFalse(list((self.root / "out").rglob("*.csv")))

    def test_preexisting_unowned_destination_rejected(self):
        self.add_job()
        self.source()
        destination = self.root / "out/MENSAL"
        destination.mkdir(parents=True)
        target = destination / "BASE_202601.csv"
        target.write_bytes(b"prior")
        self.assertEqual(self.execute()["status"], "failed")
        self.assertEqual(target.read_bytes(), b"prior")

    def test_renamed_job_reports_previous_id_without_adopting_output(self):
        job = self.add_job(id="balancete")
        self.source()
        self.execute()
        target = self.root / "out/MENSAL/BASE_202601.csv"
        previous = target.read_bytes()
        job["id"] = "balancete_BRA"
        result = self.execute()
        self.assertTrue(any("mantenha o ID anterior 'balancete'" in f["error"] for f in result["failures"]))
        self.assertEqual(target.read_bytes(), previous)

    def test_discovery_excludes_temp_metadata_and_outputs(self):
        self.add_job("xlsx-to-csv")
        self.workbook()
        self.workbook("~$TEMP_202601.xlsx")
        (self.root / "in/.preingesta-stage-x").mkdir()
        self.workbook(".preingesta-stage-x/TEMP_202601.xlsx")
        result = self.execute()
        self.assertEqual(result["found"], 1)
        self.assertEqual(result["status"], "success")

    def test_continue_on_error_and_fail_fast(self):
        self.add_job()
        self.add_job("txt-tunnel", id="txt", final_path="other_output")
        self.source("INVALID.csv")
        (self.root / "in/valid.txt").write_bytes(b"a")
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertEqual((self.root / "other_output/valid.txt").read_bytes(), b"a")
        self.cfg["settings"]["continue_on_error"] = False
        (self.root / "other_output/valid.txt").unlink()
        self.execute()
        self.assertFalse((self.root / "other_output/valid.txt").exists())

    def test_corrupt_history_is_not_replaced(self):
        path = self.root / "state"
        path.mkdir()
        (path / "history.json").write_bytes(b"{corrupt")
        with self.assertRaisesRegex(ValueError, "Histórico corrompido"):
            self.execute()
        self.assertEqual((path / "history.json").read_bytes(), b"{corrupt")

    def test_lock_prevents_concurrent_run_and_releases_on_exception(self):
        self.add_job()
        self.source()
        target = self.root / "out/MENSAL/.preingesta-run.lock"
        with locks([target], "test"):
            with self.assertRaisesRegex(RuntimeError, "concorrente"):
                self.execute()
        self.assertEqual(self.execute()["status"], "success")

    def test_relative_paths_independent_of_cwd(self):
        self.add_job()
        self.source()
        cwd = Path.cwd()
        try:
            os.chdir(tempfile.gettempdir())
            self.assertEqual(self.execute()["status"], "success")
        finally:
            os.chdir(cwd)

    def test_empty_pattern_warning(self):
        self.add_job()
        self.cfg["metadata-builder"] = []
        result = self.execute()
        self.assertEqual(result["status"], "warning")
        self.assertTrue(result["warnings"])

    def test_mdb_mock_contract_star_and_missing(self):
        job = self.add_job("mdb-to-csv")
        self.source("FIP_202603.mdb", "mock")
        result = self.execute(mdb_backend=FakeMdb())
        self.assertEqual(result["status"], "success")
        self.assertEqual(len(result["outputs"]), 2)
        self.assertEqual(self.read_csv(result["outputs"][0])[1], ["001", "123.4567890123456789", "FIP_202603.mdb", "202603"])
        job["tabs"] = ["MISSING"]
        result = self.execute(mdb_backend=FakeMdb())
        self.assertIn("inexistentes", result["failures"][0]["error"])

    def test_mdb_selection_uses_access_table_spelling(self):
        self.add_job("mdb-to-csv", tabs=["valorescacred1"])
        self.source("FIP_202603.mdb", "mock")
        result = self.execute(mdb_backend=FakeMdb(tables=["ValoresCACred1", "Outra"]))
        self.assertEqual(result["status"], "success", result["failures"])
        self.assertEqual([Path(p).name for p in result["outputs"]], ["ValoresCACred1_202603.csv"])

    def test_mdb_mock_incomplete_not_success(self):
        self.add_job("mdb-to-csv")
        self.source("FIP_202603.mdb", "mock")
        result = self.execute(mdb_backend=FakeMdb(incomplete=True))
        self.assertEqual(result["status"], "failed")
        self.assertNotIn("last_success", next(iter(self.history().values())))
        self.assertFalse(list((self.root / "out").rglob("*.csv")))

    def test_mdb_subprocess_error_is_propagated(self):
        if os.name != "nt":
            self.skipTest("Verificação da invocação Windows")
        self.add_job("mdb-to-csv")
        source = self.source("FIP_202603.mdb", "mock")
        self.config_path.write_text(json.dumps(self.cfg), encoding="utf-8")
        job = load_config(self.config_path)["mdb-to-csv"][0]
        with patch("pre_ingesta.converters.subprocess.run") as invoke:
            invoke.return_value.returncode = 1
            invoke.return_value.stderr = "provider unavailable x86"
            with self.assertRaisesRegex(RuntimeError, "provider unavailable"):
                MdbBackend().inspect(source, job, self.root)
            args = invoke.call_args.args[0]
            self.assertIn("-File", args)
            self.assertNotIn("-Command", args)

    def test_configuration_validation_before_any_outputs(self):
        job = self.add_job()
        self.source()
        cases = [({"output_encoding": "utf-8-sig"}, {}), ({"output_delimiter": ";"}, {}),
                 ({}, {"delimiter": "xx"}), ({}, {"encoding": "not-an-encoding"}),
                 ({}, {"have_mes_ref": "true"}), ({}, {"mes_ref_regex": "[0-9]{6}"})]
        cases.extend(({"mes_ref": value}, {}) for value in [202608, None, "", "20268", "202600", "202613"])
        cases.extend(({}, {"mes_ref_separator": value}) for value in [42, "/", "*", "\n"])
        cases.extend(({}, {"prefix": value}) for value in [42, "../", "pasta\\", "C:", "nome*", "x\n"])
        for settings, changes in cases:
            with self.subTest(settings=settings, changes=changes):
                old_settings, old_job = dict(self.cfg["settings"]), dict(job)
                self.cfg["settings"].update(settings)
                job.update(changes)
                with self.assertRaises((ValueError, TypeError)):
                    self.execute()
                self.assertFalse((self.root / "out").exists())
                self.cfg["settings"] = old_settings
                job.clear()
                job.update(old_job)

    def test_invalid_tabs_and_duplicate_ids(self):
        job = self.add_job("xlsx-to-csv", tabs=["*", "A"])
        with self.assertRaisesRegex(ValueError, "tabs"):
            self.execute()
        job["tabs"] = ["*"]
        self.add_job(id="job")
        with self.assertRaisesRegex(ValueError, "id duplicado"):
            self.execute()

    def test_source_destination_equivalence(self):
        self.add_job(final_path="in")
        self.source()
        result = self.execute()
        self.assertIn("equivalentes", result["failures"][0]["error"])

    def test_previous_metadata_filename_is_always_excluded(self):
        self.add_job()
        self.source()
        job = self.cfg["metadata-builder"][0]
        job["final_path"] = "out/generated"
        self.assertEqual(self.execute()["status"], "success")
        job["output_filename"] = "renamed_metadata.csv"
        result = self.execute()
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["metadata"][0]["files"], 1)

    def test_removed_source_is_reported_as_orphan(self):
        self.add_job()
        source = self.source()
        self.execute()
        source.rename(self.root / "archived_source.csv")
        result = self.execute()
        self.assertEqual(result["status"], "failed")
        self.assertTrue(any("sem origem/job ativo" in f["error"] for f in result["failures"]))

    def test_configuration_rejects_invalid_json_and_duplicate_keys(self):
        for payload in ('{"settings":{}, "settings":{}}', '{"settings":{"continue_on_error":NaN}}', '{"settings":{},}'):
            self.config_path.write_text(payload, encoding="utf-8")
            with self.assertRaises(ValueError):
                load_config(self.config_path)

    def test_independent_metadata_scope_can_complete_after_failure(self):
        self.add_job()
        self.source("INVALID.csv")
        good_scope = self.root / "independent"
        good_scope.mkdir()
        (good_scope / "valid.csv").write_text("A\ntext\n", encoding="utf-8")
        self.cfg["metadata-builder"].append({"id": "independent", "source_path": "independent", "final_path": ".", "output_filename": "independent_metadata.csv"})
        result = self.execute()
        self.assertEqual([m["status"] for m in result["metadata"]], ["failed", "success"])

    def test_metadata_input_mutation_preserves_previous(self):
        self.add_job()
        self.source()
        self.execute()
        target = self.root / "file_metadata.csv"
        previous = target.read_bytes()
        from pre_ingesta.metadata import inspect_file as original_inspect

        def changed(path, *args, **kwargs):
            yield from original_inspect(path, *args, **kwargs)
            path.write_bytes(path.read_bytes() + b"002,NA,0,BASE_202601.csv,202601\n")

        with patch("pre_ingesta.metadata.inspect_file", side_effect=changed):
            result = self.execute()
        self.assertEqual(result["metadata"][0]["status"], "failed")
        self.assertEqual(target.read_bytes(), previous)


@unittest.skipUnless(os.environ.get("PREINGESTA_TEST_MDB"), "Integração MDB pendente: forneça fixture sintética PREINGESTA_TEST_MDB e driver Windows")
class MdbIntegration(unittest.TestCase):
    def test_real_windows_provider(self):
        """Opt-in: fixture própria, pequena, não produtiva. Nunca roda por padrão."""
        source = Path(os.environ["PREINGESTA_TEST_MDB"]).resolve()
        architecture = os.environ.get("PREINGESTA_TEST_MDB_ARCH", "x86")
        job = {"mdb_architecture": architecture, "mdb_providers": ["Microsoft.Jet.OLEDB.4.0", "Microsoft.ACE.OLEDB.12.0", "Microsoft.ACE.OLEDB.16.0"]}
        with tempfile.TemporaryDirectory() as scratch:
            backend = MdbBackend()
            tables = backend.inspect(source, job, scratch)
            self.assertTrue(tables)
            self.assertFalse(any(t.startswith("MSys") for t in tables))
            extracted = backend.extract(source, job, tables, scratch)
            self.assertEqual(set(extracted), set(tables))
            headers = {}
            for name, path in extracted.items():
                with path.open(encoding="utf-8-sig", newline="") as stream:
                    headers[name] = next(csv.reader(stream))
                    self.assertTrue(headers[name])
            schema = backend.extract(source, job, tables, scratch, headers_only=True)
            for name, path in schema.items():
                with path.open(encoding="utf-8-sig", newline="") as stream:
                    self.assertEqual(list(csv.reader(stream)), [headers[name]])


if __name__ == "__main__":
    unittest.main()
