"""Traduz as tabelas de configuração do Excel para os parâmetros do fluxo."""

import re
from contextlib import closing
from zipfile import BadZipFile

from openpyxl import load_workbook

BOOLEAN_FIELDS = {"have_mes_ref", "continue_on_error", "recursive", "allow_empty", "has_header", "nullable"}
LIST_FIELDS = {"tabs", "source_paths", "extensions", "mdb_providers", "fields"}
RULE_SHEETS = ("txt_formats", "overrides")


def _boolean(value, field):
    token = str(value).strip().casefold()
    if token in ("sim", "verdadeiro", "true", "1"):
        return True
    if token in ("não", "nao", "falso", "false", "0"):
        return False
    raise ValueError(f"{field}: use Sim ou Não")


def _items(value):
    return [item.strip() for item in re.split(r"[;\r\n]", str(value)) if item.strip()]


def _parameter(field, value):
    if field in BOOLEAN_FIELDS:
        return _boolean(value, field)
    if field in LIST_FIELDS:
        return _items(value)
    if field == "column_formats":
        formats = {}
        for item in _items(value):
            name, _, mask = item.rpartition("=")
            name = name.strip()
            if not name or name in formats:
                raise ValueError("column_formats: use Coluna=000000 uma vez por coluna")
            formats[name] = mask.strip()
        return formats
    if field == "mes_ref_separator":
        return {"<espaço>": " ", "<vazio>": ""}.get(value, value)
    if field in ("id", "mes_ref"):
        return str(value).strip()
    if field == "sample_bytes" and isinstance(value, str) and value.isdecimal():
        return int(value)
    return value


def _rows(sheet):
    """Lê pela posição dos cabeçalhos, inclusive linhas acrescentadas fora da tabela."""
    headers = None
    for number, cells in enumerate(sheet.iter_rows(), 1):
        filled = {i: cell for i, cell in enumerate(cells) if cell.value not in (None, "")}
        if not any(str(c.value).strip() for c in filled.values()):
            continue
        label = f"Aba '{sheet.title}', linha {number}"
        if headers is None:
            headers = {i: str(c.value).strip().casefold() for i, c in filled.items() if str(c.value).strip()}
            if len(set(headers.values())) != len(headers):
                raise ValueError(f"{label}: cabeçalho duplicado")
            continue
        row = {headers[i]: cell.value for i, cell in filled.items() if i in headers}
        try:
            if not _boolean(row.pop("ativo", True), "ativo"):
                continue
        except ValueError as exc:
            raise ValueError(f"{label}: {exc}") from exc
        if filled.keys() - headers.keys():
            raise ValueError(f"{label}: célula preenchida em coluna sem cabeçalho")
        for cell in filled.values():
            if cell.data_type in ("f", "e"):
                raise ValueError(f"{label}, {cell.coordinate}: use um valor sem fórmula ou erro do Excel")
        if row:
            yield label, row


def _parameters(label, row):
    try:
        return {key: _parameter(key, value) for key, value in row.items()}
    except ValueError as exc:
        raise ValueError(f"{label}: {exc}") from exc


def _settings(sheet):
    settings = {}
    for label, row in _rows(sheet):
        key = str(row.get("parametro", "")).strip().casefold()
        if not key or row.keys() - {"parametro", "valor", "descricao"}:
            raise ValueError(f"{label}: use as colunas parametro e valor")
        if "valor" not in row:
            continue
        if key in settings:
            raise ValueError(f"{label}: parâmetro duplicado '{key}'")
        settings.update(_parameters(label, {key: row["valor"]}))
    return settings


def _metadata_rules(sheets, jobs):
    # Uma seleção parcial pode omitir o catálogo ao qual uma regra pertence.
    by_id = {job["id"]: job for job in jobs}
    overrides = {}
    for name in RULE_SHEETS:
        if name not in sheets or not by_id:
            continue
        for label, row in _rows(sheets[name]):
            job_id = str(row.pop("job_id", "")).strip()
            if not job_id:
                raise ValueError(f"{label}: informe job_id")
            if job_id not in by_id:
                continue
            rules = by_id[job_id].setdefault(name, [])
            if name == "txt_formats":
                rules.append(_parameters(label, row))
                continue
            pattern, column = row.pop("file_pattern", None), row.pop("column", None)
            if not pattern or not column:
                raise ValueError(f"{label}: informe file_pattern e column")
            key = job_id, pattern
            if key not in overrides:
                overrides[key] = {}
                rules.append({"file_pattern": pattern, "columns": overrides[key]})
            if column in overrides[key]:
                raise ValueError(f"{label}: regra duplicada para '{column}'")
            overrides[key][column] = _parameters(label, row)


def read_workbook(path, sections):
    try:
        workbook = load_workbook(path, read_only=True, keep_links=False)
    except BadZipFile as exc:
        raise ValueError(f"Planilha de configuração XLSX inválida: {path}") from exc
    with closing(workbook):
        sheets = {}
        for sheet in workbook.worksheets:
            name = sheet.title.strip().casefold()
            if name in sheets:
                raise ValueError(f"Aba duplicada: {name}")
            if name not in ("settings", *sections, *RULE_SHEETS):
                if any(any(value is not None for value in row) for row in sheet.values):
                    raise ValueError(f"Aba de configuração desconhecida: {sheet.title}")
                continue
            sheets[name] = sheet

        config = {"settings": _settings(sheets["settings"]) if "settings" in sheets else {}}
        for section in sections:
            if section not in sheets:
                continue
            config[section] = []
            for label, row in _rows(sheets[section]):
                if "id" not in row:
                    raise ValueError(f"{label}: informe o id")
                if section == "metadata-builder" and row.keys() & set(RULE_SHEETS):
                    raise ValueError(f"{label}: preencha txt_formats e overrides nas abas próprias")
                config[section].append(_parameters(label, row))
        _metadata_rules(sheets, config.get("metadata-builder", []))
        return config

