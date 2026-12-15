"""Conversores de origem com publicação pelo mesmo escritor CSV."""

import codecs
import csv
import fnmatch
import io
import json
import math
import os
import re
import subprocess
from contextlib import closing
from datetime import date, datetime, time
from functools import partial
from pathlib import Path

from .common import csv_rows, mes_ref, output_filename, selected_names, write_converted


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
    month = mes_ref(source, job) if processor in ("xlsx-to-csv", "mdb-to-csv") else None
    suffix = job.get("mes_ref_separator", "_") + month if month else ""
    result = []
    for selector in selectors:
        stem = selector + suffix if selector is not None else source.stem
        extension = ".txt" if processor == "txt-tunnel" else ".csv"
        filename = output_filename(job.get("prefix", "") + stem, extension)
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
            if cell.data_type == "e" and (cell.row == 1 or formula_policy != "cached_or_blank"):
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


def _cached_rows_or_blank(sheet, converters, formula_cells, issues):
    """Lê o cache antes que o pandas converta erros do Excel em NaN e descarte linhas vazias."""
    from openpyxl.utils import get_column_letter

    sheet.reset_dimensions()
    for number, cells in enumerate(sheet.iter_rows(min_row=2, max_col=len(converters)), 2):
        row = []
        for index, cell in enumerate(cells):
            value = cell.value
            issue = None
            if cell.data_type == "e" or (isinstance(value, float) and math.isnan(value)):
                issue = "cell_errors"
            elif value is None and (number, index + 1) in formula_cells:
                issue = "missing_cache"
            if issue:
                stats = issues.setdefault(issue, {"count": 0, "examples": []})
                stats["count"] += 1
                if len(stats["examples"]) < 5:
                    stats["examples"].append(f"{sheet.title}!{get_column_letter(index + 1)}{number}")
                value = None
            elif isinstance(value, float) and value.is_integer():
                value = int(value)  # Mesmo formato numérico de pandas.read_excel.
            row.append(converters[index](value))
        if any(row):
            yield row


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
            issues = {}
            if job["formula_policy"] == "cached_or_blank":
                rows = _cached_rows_or_blank(workbook.book[name], converters, set(formula_cells), issues)
            else:
                frame = pd.read_excel(workbook, sheet_name=name, header=None, skiprows=1,
                                      names=list(range(len(header))), converters=converters, na_filter=False)
                for row, column in formula_cells:
                    if row - 2 >= len(frame) or frame.iat[row - 2, column - 1] == "":
                        raise ValueError(f"Fórmula sem valor em cache: {name}!{get_column_letter(column)}{row}. "
                                         "Recalcule e salve a planilha no Excel antes de exportar.")
                rows = (row for row in frame.itertuples(index=False, name=None) if any(row))
            temp = Path(stage) / f"{index}.csv"
            info = write_converted(temp, header, rows, source, job, settings)
            if issues:
                info["excel_issues"] = issues
            results.append(output | info | {"temp": str(temp)})
    return results


def _txt_format(output, config):
    from .metadata import catalog_path, catalog_roots

    target = Path(output["path"])
    formats = []
    for meta in config["metadata-builder"]:
        if ".txt" not in meta["extensions"]:
            continue
        for root in catalog_roots(meta):
            if target.is_relative_to(root) and (meta["recursive"] or target.parent == root):
                relative = catalog_path(target, root, meta).as_posix()
                formats.extend(fmt for fmt in meta["txt_formats"] if fnmatch.fnmatchcase(relative, fmt["file_pattern"]))
                break
    if formats:
        fmt = formats[0]
        if any(other != fmt for other in formats[1:]):
            raise ValueError(f"Formatos TXT conflitantes para {target}")
        return fmt
    return None


def _txt_delimiter(stream):
    # Use o cabeçalho para que vírgulas decimais nos dados não confundam a detecção.
    first = next((line for line in stream if line.strip()), "")
    stream.seek(0)
    header = re.sub(r'"(?:[^"]|"")*"', "", first)
    return next((sep for sep in ("|", "\t", ";", ",") if sep in header), "|")


def _write_txt(original, target, delimiter, fmt, headers_only):
    # Guarde um registro lógico por vez para preservar a grafia e a quebra de linha.
    lines = []

    def capture():
        for line in original:
            lines.append(line)
            yield line

    has_header = not fmt or fmt["has_header"]
    fields = fmt.get("fields") if fmt else None
    if headers_only and not has_header:
        csv.writer(target, delimiter="|").writerow(fields)
        return

    width = len(fields) if fields else None
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, delimiter="|")
    reader = csv.reader(capture(), delimiter=delimiter, strict=True)
    for row in reader:
        raw = "".join(lines)
        lines.clear()
        body = raw.rstrip("\r\n")
        ending = raw[len(body):]
        if not row:
            if not headers_only:
                target.write(ending)
            continue
        # Um delimitador além das colunas declaradas é um terminador da origem.
        trailing = len(body) - len(body.rstrip(delimiter))
        extra = min(trailing, max(0, len(row) - (width or 1)))
        if extra:
            del row[-extra:]
            body = body[:-extra]
        if has_header:
            if not any(value.strip() for value in row):
                raise ValueError("TXT sem cabeçalho utilizável")
            if fields and row != fields:
                raise ValueError("Cabeçalho TXT não corresponde a fields")
            width = len(row)
            has_header = False
        if delimiter != "|":
            buffer.seek(0)
            buffer.truncate()
            writer.writerow(row)
            body = buffer.getvalue()[:-2]  # O writer termina cada registro com CRLF.
        if body.endswith("|"):
            body += '""'  # Última coluna real com valor vazio.
        target.write(body + ending)
        if headers_only:
            return
    if headers_only:
        raise ValueError("Modelo TXT sem cabeçalho")


def _prepare_txt(source, output, config, stage, *, headers_only=False):
    fmt = _txt_format(output, config)
    if fmt:
        encoding = fmt["encoding"]
    else:
        # Sem BOM, trate cada byte literalmente. Os separadores são ASCII tanto
        # em UTF-8 quanto em Windows-1252, inclusive em arquivos com bytes legados.
        candidates = _csv_encodings(source, "auto")
        encoding = candidates[0] if len(candidates) == 1 else "latin-1"
    temp = Path(stage) / "payload.txt"
    with source.open(encoding=encoding, newline="", errors="surrogateescape") as original, \
            temp.open("w", encoding=encoding, newline="", errors="surrogateescape") as target:
        delimiter = fmt["delimiter"] if fmt else _txt_delimiter(original)
        _write_txt(original, target, delimiter, fmt, headers_only)
    return [output | {"temp": str(temp), "record_count": 0 if headers_only else None,
                      "txt_delimiter": "|", "control_columns": []}]


def _csv_encodings(path, configured):
    if configured != "auto":
        return [configured]
    with path.open("rb") as stream:
        start = stream.read(4)
    for marker, enc in ((codecs.BOM_UTF32_LE, "utf-32"), (codecs.BOM_UTF32_BE, "utf-32"),
                        (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16"),
                        (codecs.BOM_UTF8, "utf-8-sig")):
        if start.startswith(marker):
            return [enc]
    return ["utf-8", "windows-1252"]


def _legacy_csv_lines(stream, unmapped):
    """Preserva a posição e o valor dos bytes sem caractere atribuído no CP1252."""
    def preserve(match):
        byte = ord(match[0]) - 0xDC00
        key = f"0x{byte:02X}"
        unmapped[key] = unmapped.get(key, 0) + 1
        return chr(byte)

    escaped = re.compile(r"[\udc80-\udcff]")
    for line in stream:
        yield escaped.sub(preserve, line)


def _prepare_csv(source, job, output, stage, settings, *, template=None):
    path = template or source
    temp = Path(stage) / "converted-0.csv"
    candidates = _csv_encodings(path, job["encoding"])
    for enc in candidates:
        unmapped = {}
        legacy = job["encoding"] == "auto" and enc == "windows-1252"
        errors = "surrogateescape" if legacy or template else "strict"
        try:
            with path.open(encoding=enc, errors=errors, newline="") as stream:
                lines = _legacy_csv_lines(stream, unmapped) if legacy else stream
                header, rows = csv_rows(lines, job["delimiter"])
                if template:
                    # O buffer pode alcançar dados antigos inválidos depois do cabeçalho.
                    for name in header:
                        name.encode("utf-8")
                    rows = ()
                info = write_converted(temp, header, rows, source, job, settings)
        except (UnicodeDecodeError, UnicodeEncodeError):
            if enc == candidates[-1]:
                raise
            continue
        if job["encoding"] == "auto":
            info["source_encoding"] = enc
            if unmapped:
                info["unmapped_bytes"] = unmapped
        return [output | info | {"temp": str(temp)}]


def prepare_headers(source, template, processor, job, outputs, stage, config, mdb_backend):
    if processor == "csv-encoding-conversor":
        return _prepare_csv(source, job, outputs[0], stage, config["settings"], template=template)
    if processor == "txt-tunnel":
        return _prepare_txt(template, outputs[0], config, stage, headers_only=True)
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
        names = [o["selector"] for o in outputs]
        raw = mdb_backend.extract(template, job, names, stage, headers_only=True)
        for name in names:
            with Path(raw[name]).open(encoding="utf-8-sig", newline="") as stream:
                header, _ = csv_rows(stream, ",")
                headers.append(header)
    results = []
    for index, (output, header) in enumerate(zip(outputs, headers, strict=True)):
        temp = Path(stage) / f"header-{index}.csv"
        info = write_converted(temp, header, (), source, job, config["settings"])
        results.append(output | info | {"temp": str(temp)})
    return results


def prepare(source, processor, job, outputs, stage, config, mdb_backend):
    settings = config["settings"]
    if processor == "csv-encoding-conversor":
        return _prepare_csv(source, job, outputs[0], stage, settings)
    if processor == "xlsx-to-csv":
        return _excel_prepare(source, job, outputs, stage, settings)
    if processor == "txt-tunnel":
        return _prepare_txt(source, outputs[0], config, stage)
    names = [o["selector"] for o in outputs]
    raw = mdb_backend.extract(source, job, names, stage)
    if set(raw) != set(names) or not all(Path(p).is_file() for p in raw.values()):
        raise ValueError("Extração MDB incompleta: tabelas solicitadas sem arquivo")
    result = []
    for index, output in enumerate(outputs):
        temp = Path(stage) / f"converted-{index}.csv"
        with open(raw[output["selector"]], encoding="utf-8-sig", newline="") as stream:
            header, rows = csv_rows(stream, ",")
            info = write_converted(temp, header, rows, source, job, settings)
        result.append(output | info | {"temp": str(temp)})
    return result
