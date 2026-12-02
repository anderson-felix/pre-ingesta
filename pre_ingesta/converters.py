"""Conversores de origem com publicação pelo mesmo escritor CSV."""

import csv
import fnmatch
import json
import math
import os
import shutil
import subprocess
from contextlib import closing
from datetime import date, datetime, time
from functools import partial
from pathlib import Path

from .common import csv_rows, safe_component, selected_names, write_converted


class MdbBackend:
    """Protocolo isolado para testes sem Access. Nenhum dado entra em código PS."""

    def _call(self, source, job, stage, operation, names=None):
        if os.name != "nt":
            raise RuntimeError("MDB requer Windows, Windows PowerShell e provedor Jet/ACE na arquitetura configurada")
        architecture = job["mdb_architecture"]
        windows = Path(os.environ.get("WINDIR", r"C:\Windows"))
        directory = "SysWOW64" if architecture == "x86" else "System32"
        if architecture == "x64" and os.environ.get("PROCESSOR_ARCHITEW6432"):
            directory = "Sysnative"
        powershell = windows / directory / "WindowsPowerShell/v1.0/powershell.exe"
        if not powershell.is_file():
            raise RuntimeError(f"Windows PowerShell {architecture} não encontrado: {powershell}; ajuste mdb_architecture e instale o provedor correspondente")
        stage = Path(stage)
        request, manifest = stage / "request.json", stage / "manifest.json"
        request.write_text(json.dumps({
            "source": str(source), "directory": str(stage), "operation": operation,
            "architecture": architecture, "providers": job["mdb_providers"],
            "tables": names or [], "manifest": str(manifest),
        }, ensure_ascii=True), encoding="utf-8")
        command = [str(powershell), "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
                   str(Path(__file__).with_name("extract_mdb.ps1")), "-RequestPath", str(request)]
        result = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="strict",
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if result.returncode:
            raise RuntimeError(f"Extração MDB falhou ({architecture}, providers={job['mdb_providers']}): {result.stderr.strip() or result.stdout.strip()}")
        if not manifest.is_file():
            raise RuntimeError("PowerShell não produziu o manifesto esperado")
        return json.loads(manifest.read_text(encoding="utf-8-sig"))

    def inspect(self, source, job, stage):
        return self._call(source, job, stage, "inspect")["tables"]

    def extract(self, source, job, names, stage, *, headers_only=False):
        manifest = self._call(source, job, stage, "headers" if headers_only else "extract", names)
        outputs = manifest.get("outputs", [])
        if [o["table"] for o in outputs] != names:
            raise ValueError("Manifesto MDB incompleto: nem todas as tabelas foram extraídas")
        return {o["table"]: Path(stage) / o["file"] for o in outputs}


def plan(source, processor, job, scratch, mdb_backend, *, template=None):
    if processor == "xlsx-to-csv":
        if source.suffix.lower() == ".xls":
            raise ValueError("Formato .xls não suportado; salve como .xlsx. openpyxl não lê o formato binário .xls")
        import pandas as pd
        with pd.ExcelFile(template or source, engine="openpyxl") as workbook:
            selectors = selected_names(workbook.sheet_names, job["tabs"])
    elif processor == "mdb-to-csv":
        selectors = selected_names(mdb_backend.inspect(template or source, job, scratch), job["tabs"], case_sensitive=False)
    else:
        selectors = [None]
    result = []
    for selector in selectors:
        if selector is not None:
            name = f"{source.stem}__{safe_component(selector)}.csv"
        else:
            name = source.name if processor == "txt-tunnel" else source.stem + ".csv"
        filename = job.get("prefix", "") + name
        result.append({"path": str(Path(job["final_path"]) / filename), "selector": selector})
    # Windows filenames are case insensitive even when a test runs elsewhere.
    names = [Path(o["path"]).name.casefold() for o in result]
    if len(set(names)) != len(names):
        raise ValueError("Colisão de nomes de abas/tabelas após sanitização")
    return result


def excel_value(value, mask=None):
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        raise ValueError("Célula Excel contém erro no valor em cache")
    if mask and isinstance(value, (int, float)) and not isinstance(value, bool):
        if int(value) != value or value < 0:
            raise ValueError(f"Máscara {mask} exige inteiro não negativo: {value}")
        return str(int(value)).zfill(len(mask))
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    if isinstance(value, bool):
        return "true" if value else "false"
    return str(value)


def _excel_layout(sheet, formula_policy):
    """Obtém a largura real e identifica fórmulas antes da leitura dos valores pelo pandas."""
    sheet.reset_dimensions()
    header, formulas = [], []
    width = 0
    for cells in sheet.iter_rows():
        for cell in cells:
            if cell.value is None:
                continue
            width = max(width, cell.column)
            if cell.data_type == "e":
                raise ValueError(f"Célula Excel contém erro: {sheet.title}!{cell.coordinate}={cell.value}")
            if cell.data_type == "f":
                if cell.row == 1 or formula_policy == "reject":
                    raise ValueError(f"Fórmula não permitida em {sheet.title}!{cell.coordinate}")
                formulas.append((cell.row, cell.column))
            if cell.row == 1:
                header.extend([""] * (cell.column - len(header)))
                header[-1] = excel_value(cell.value)
    if not header:
        raise ValueError(f"Aba sem cabeçalho: {sheet.title}")
    header.extend([""] * (width - len(header)))
    return header, formulas


def _excel_prepare(source, job, outputs, stage, settings):
    import pandas as pd
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    results = []
    with pd.ExcelFile(source, engine="openpyxl") as workbook, closing(
        load_workbook(source, read_only=True, data_only=False)
    ) as formulas:
        for index, output in enumerate(outputs):
            name = output["selector"]
            header, formula_cells = _excel_layout(formulas[name], job["formula_policy"])
            masks = job["column_formats"]
            missing = set(masks) - set(header)
            if missing:
                raise ValueError(f"column_formats não encontrado no cabeçalho da aba {name}: {sorted(missing)}")
            # Converte antes da inferência de tipos para preservar códigos como "001" e literais "NA".
            converters = {i: partial(excel_value, mask=masks.get(label)) for i, label in enumerate(header)}
            frame = pd.read_excel(workbook, sheet_name=name, header=None, skiprows=1,
                                  names=list(range(len(header))), converters=converters, na_filter=False)
            for row, column in formula_cells:
                if row - 2 >= len(frame) or frame.iat[row - 2, column - 1] == "":
                    raise ValueError(f"Fórmula sem valor em cache: {name}!{get_column_letter(column)}{row}")
            rows = (row for row in frame.itertuples(index=False, name=None) if any(row))
            temp = Path(stage) / f"{index}.csv"
            info = write_converted(temp, header, rows, source, job, settings)
            results.append(output | info | {"temp": str(temp)})
    return results


def _txt_template_header(template, output, config, temp):
    from .metadata import detectar_encoding, detectar_separador

    target = Path(output["path"])
    formats = []
    for meta in config["metadata-builder"]:
        if ".txt" not in meta["extensions"] or not target.is_relative_to(meta["source_path"]):
            continue
        relative = target.relative_to(meta["source_path"]).as_posix()
        if not meta["recursive"] and "/" in relative:
            continue
        formats.extend(fmt for fmt in meta["txt_formats"] if fnmatch.fnmatchcase(relative, fmt["file_pattern"]))
    if formats:
        fmt = formats[0]
        if any(other != fmt for other in formats[1:]):
            raise ValueError(f"Formatos TXT conflitantes para {target}")
        encoding, delimiter = fmt["encoding"], fmt["delimiter"]
    else:
        fmt = None
        encoding = detectar_encoding(template, 50_000)
        delimiter = detectar_separador(template, encoding)
    with temp.open("w", encoding=encoding, newline="") as stream:
        if fmt and not fmt["has_header"]:
            csv.writer(stream, delimiter=delimiter).writerow(fmt["fields"])
        else:
            with template.open(encoding=encoding, errors="surrogateescape", newline="") as original:
                def header_lines():
                    for line in original:
                        stream.write(line)
                        yield line

                header, _ = csv_rows(header_lines(), delimiter)
            if not any(name.strip() for name in header):
                raise ValueError(f"Modelo TXT sem cabeçalho: {template}")
            if fmt and "fields" in fmt and header != fmt["fields"]:
                raise ValueError(f"Cabeçalho TXT não corresponde a fields: {template}")
    return [output | {"temp": str(temp), "record_count": 0, "control_columns": []}]


def prepare_headers(source, template, processor, job, outputs, stage, config, mdb_backend):
    if processor == "txt-tunnel":
        return _txt_template_header(template, outputs[0], config, Path(stage) / "payload.txt")
    headers = []
    if processor == "xlsx-to-csv":
        from openpyxl import load_workbook
        with closing(load_workbook(template, read_only=True, data_only=False)) as book:
            for output in outputs:
                sheet = book[output["selector"]]
                width = sheet.max_column
                sheet.reset_dimensions()
                first = next(sheet.iter_rows(max_row=1), ())
                if any(c.data_type in ("f", "e") for c in first):
                    raise ValueError(f"Fórmula ou erro no cabeçalho da aba {sheet.title}")
                header = [excel_value(c.value) for c in first]
                missing = set(job["column_formats"]) - set(header)
                if missing:
                    raise ValueError(f"column_formats não encontrado no cabeçalho da aba {sheet.title}: {sorted(missing)}")
                header.extend([""] * ((width or 0) - len(header)))
                headers.append(header)
    else:
        if processor == "mdb-to-csv":
            names = [o["selector"] for o in outputs]
            raw = mdb_backend.extract(template, job, names, stage, headers_only=True)
            paths = [Path(raw[name]) for name in names]
            encoding, delimiter = "utf-8-sig", ","
        else:
            paths = [template]
            encoding, delimiter = job["encoding"], job["delimiter"]
        for path in paths:
            with path.open(encoding=encoding, errors="surrogateescape", newline="") as stream:
                header, _ = csv_rows(stream, delimiter)
                for name in header:
                    name.encode("utf-8")  # Rejeita bytes inválidos no cabeçalho mesmo com buffer de leitura antecipada.
                headers.append(header)
    results = []
    for index, (output, header) in enumerate(zip(outputs, headers, strict=True)):
        temp = Path(stage) / f"header-{index}.csv"
        info = write_converted(temp, header, (), source, job, config["settings"])
        results.append(output | info | {"temp": str(temp)})
    return results


def prepare(source, processor, job, outputs, stage, settings, mdb_backend):
    if processor == "xlsx-to-csv":
        return _excel_prepare(source, job, outputs, stage, settings)
    if processor == "txt-tunnel":
        temp = Path(stage) / "payload.txt"
        shutil.copyfile(source, temp)
        return [outputs[0] | {"temp": str(temp), "record_count": None}]
    if processor == "mdb-to-csv":
        names = [o["selector"] for o in outputs]
        raw = mdb_backend.extract(source, job, names, stage)
        if set(raw) != set(names) or not all(Path(p).is_file() for p in raw.values()):
            raise ValueError("Extração MDB incompleta: tabelas solicitadas sem arquivo")
        inputs = [(o, raw[o["selector"]], "utf-8-sig", ",") for o in outputs]
    else:
        inputs = [(outputs[0], source, job["encoding"], job["delimiter"])]
    result = []
    for index, (output, input_path, enc, delim) in enumerate(inputs):
        temp = Path(stage) / f"converted-{index}.csv"
        with open(input_path, encoding=enc, newline="") as stream:
            header, rows = csv_rows(stream, delim)
            info = write_converted(temp, header, rows, source, job, settings)
        result.append(output | info | {"temp": str(temp)})
    return result
