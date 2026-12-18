"""Carrega a configuração e resolve caminhos a partir da pasta do arquivo."""

import codecs
import json
import os
import re
from pathlib import Path, PureWindowsPath

from .common import INVALID_FILENAME_CHARS, canonical, normalize_name, output_filename, valid_mes_ref, within
from .excel_config import read_workbook
from .paths import absolute_path, has_glob

CONVERTERS = ("csv-encoding-conversor", "xlsx-to-csv", "mdb-to-csv", "txt-tunnel")
SECTIONS = CONVERTERS + ("metadata-builder",)
TYPES = {"String", "Boolean", "Integer", "Float", "DateTime"}
DEFAULTS = {
    "history_path": "./state/processing_history.json", "log_path": "./logs",
    "output_encoding": "utf-8", "output_delimiter": ",",
    "source_filename_column": "nome_arquivo", "mes_ref_column": "mes_ref",
    "continue_on_error": True,
}


def require(value, kind, label):
    if type(value) is not kind:
        raise ValueError(f"{label}: esperado {kind.__name__}")
    return value


def text(value, label):
    require(value, str, label)
    if not value.strip() or "\x00" in value:
        raise ValueError(f"{label}: texto vazio/inválido")
    return value


def delimiter(value):
    if type(value) is not str or len(value) != 1 or value in '\r\n\x00"':
        raise ValueError("delimiter: esperado um caractere, exceto aspas, NUL e quebras de linha")
    return value


def encoding(value):
    text(value, "encoding")
    try:
        name = codecs.lookup(value).name
        # Reject non-text codecs (base64, hex, ...).
        b"".decode(value)
        return name
    except (LookupError, TypeError) as exc:
        raise ValueError(f"Encoding de texto inválido: {value}") from exc


def resolve(base, value):
    text(value, "caminho")
    if os.name != "nt" and (PureWindowsPath(value).drive or "\\" in value):
        raise ValueError(f"Caminho Windows exige Windows ou configuração com caminho montado: {value}")
    path = Path(value).expanduser()
    if os.name == "nt" and path.root and not path.drive:
        raise ValueError(
            f"Caminho Windows com raiz mas sem unidade/compartilhamento: {value!r}. "
            "Para rede use //servidor/share/pasta ou duas barras iniciais. Para caminho local informe a unidade."
        )
    if os.name == "nt" and path.drive and not path.root:
        raise ValueError(f"Caminho relativo à unidade é ambíguo: {value!r}. Use caminho absoluto ou relativo à configuração.")
    return str(path if path.is_absolute() else (base / path).absolute())


def _job_paths(job, section, base):
    label = f"{section}[id={job['id']}]"

    def resolved(field, value):
        try:
            return resolve(base, value)
        except ValueError as exc:
            raise ValueError(f"{label}.{field}: {exc}") from exc

    job["final_path"] = resolved("final_path", job.get("final_path"))
    if has_glob(job["final_path"]):
        raise ValueError(f"{label}.final_path não aceita glob: {job['final_path']!r}")
    if section == "metadata-builder" and "source_paths" in job:
        if "source_path" in job:
            raise ValueError(f"{label}: use apenas um de source_path ou source_paths")
        values = require(job["source_paths"], list, f"{label}.source_paths")
        if not values:
            raise ValueError(f"{label}.source_paths exige pelo menos uma pasta")
        sources = [resolved(f"source_paths[{i}]", value) for i, value in enumerate(values)]
    else:
        job["source_path"] = resolved("source_path", job.get("source_path"))
        sources = [job["source_path"]]
    final = canonical(job["final_path"])
    roots = {}
    for source in sources:
        key = canonical(source)
        if key == final:
            raise ValueError("Origem e destino equivalentes")
        if section == "metadata-builder" and has_glob(source):
            raise ValueError(f"{label}: a raiz de metadados deve ser uma pasta sem glob: {source!r}")
        roots.setdefault(key, source)
    if section == "metadata-builder":
        job["source_paths"] = list(roots.values())


def unknown(data, allowed, label):
    extra = set(data) - set(allowed)
    if extra:
        raise ValueError(f"Campos desconhecidos em {label}: {sorted(extra)}")


def no_duplicates(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"Chave JSON duplicada: {key}")
        result[key] = value
    return result


def invalid_constant(value):
    raise ValueError(f"Constante inválida em JSON: {value}")


def load_config(path):
    path = absolute_path(path)
    if path.suffix.lower() == ".xlsx":
        config = read_workbook(path, SECTIONS)
    elif path.suffix.lower() == ".json":
        # Compatibilidade com chamadas antigas que passam o JSON explicitamente.
        with path.open(encoding="utf-8") as stream:
            config = json.load(stream, object_pairs_hook=no_duplicates, parse_constant=invalid_constant)
    else:
        raise ValueError(f"Formato de configuração inválido. Use uma planilha .xlsx: {path}")
    require(config, dict, "config")
    unknown(config, ("settings",) + SECTIONS, "config")
    supplied = config.get("settings", {})
    require(supplied, dict, "settings")
    unknown(supplied, set(DEFAULTS) | {"mes_ref"}, "settings")
    if "mes_ref" in supplied and not valid_mes_ref(supplied["mes_ref"]):
        raise ValueError("settings.mes_ref: use o formato AAAAMM com mês de 01 a 12, por exemplo 202608")
    settings = DEFAULTS | supplied
    if encoding(settings["output_encoding"]) != "utf-8" or settings["output_delimiter"] != ",":
        raise ValueError("Contrato de saída obrigatório: UTF-8 sem BOM, delimitador vírgula")
    require(settings["continue_on_error"], bool, "continue_on_error")
    for name in ("source_filename_column", "mes_ref_column"):
        value = text(settings[name], name)
        if normalize_name(value) != value:
            raise ValueError(f"{name} deve ser um cabeçalho já normalizado")
    if settings["source_filename_column"].casefold() == settings["mes_ref_column"].casefold():
        raise ValueError("Colunas reservadas precisam ter nomes distintos")
    for name in ("history_path", "log_path"):
        settings[name] = resolve(path.parent, settings[name])
    config["settings"] = settings
    ids = set()
    common = {"id", "source_path", "final_path"}
    for section in SECTIONS:
        jobs = config.setdefault(section, [])
        require(jobs, list, section)
        for job in jobs:
            require(job, dict, section)
            extra = {"prefix"}
            if section in CONVERTERS:
                extra |= {"have_mes_ref", "mes_ref_regex", "mes_ref_separator"}
            if section == "csv-encoding-conversor":
                extra |= {"encoding", "delimiter"}
            elif section in ("xlsx-to-csv", "mdb-to-csv"):
                extra |= {"tabs"}
                extra |= {"formula_policy", "column_formats"} if section == "xlsx-to-csv" else {"mdb_architecture", "mdb_providers"}
            elif section == "metadata-builder":
                extra |= {"source_paths", "output_filename", "schema_name", "extensions", "sample_bytes", "recursive",
                          "output_encoding", "txt_formats", "overrides", "allow_empty"}
            unknown(job, common | extra, section)
            text(job.get("id"), f"{section}.id")
            prefix = job.get("prefix")
            if prefix is not None:
                label = f"{section}[id={job['id']}].prefix"
                require(prefix, str, label)
                if INVALID_FILENAME_CHARS.search(prefix):
                    raise ValueError(f"{label}: caractere inválido para um nome de arquivo")
            if not prefix or not prefix.strip():
                # Mantém a assinatura dos históricos criados antes da opção prefix.
                job.pop("prefix", None)
            if job["id"] in ids:
                raise ValueError(f"id duplicado: {job['id']}")
            ids.add(job["id"])
            _job_paths(job, section, path.parent)
            if "have_mes_ref" in extra:
                if "mes_ref_separator" in job:
                    sep = require(job["mes_ref_separator"], str, f"{section}[id={job['id']}].mes_ref_separator")
                    if INVALID_FILENAME_CHARS.search(sep):
                        raise ValueError(f"mes_ref_separator inválido para um nome de arquivo: {sep!r}")
                    if sep == "_":
                        job.pop("mes_ref_separator")  # Equivalente ao padrão também no histórico.
                if section != "txt-tunnel" or "have_mes_ref" in job:
                    require(job.get("have_mes_ref"), bool, "have_mes_ref")
                if "mes_ref_regex" in job:
                    pattern = re.compile(text(job["mes_ref_regex"], "mes_ref_regex"))
                    if "mes_ref" not in pattern.groupindex:
                        raise ValueError("mes_ref_regex exige grupo nomeado (?P<mes_ref>...)")
            if section == "csv-encoding-conversor":
                if job.get("encoding") != "auto":
                    encoding(job.get("encoding"))
                delimiter(job.get("delimiter"))
            if section in ("xlsx-to-csv", "mdb-to-csv"):
                tabs = job.get("tabs")
                tabs = [tabs] if tabs == "*" else tabs
                require(tabs, list, "tabs")
                if not tabs or any(type(t) is not str or not t.strip() for t in tabs):
                    raise ValueError("tabs exige pelo menos um nome ou *")
                if len(set(tabs)) != len(tabs) or ("*" in tabs and tabs != ["*"]):
                    raise ValueError("tabs duplicadas ou '*' combinado com nomes explícitos")
                job["tabs"] = tabs
            if section == "xlsx-to-csv":
                job.setdefault("formula_policy", "reject")
                if job["formula_policy"] not in ("reject", "cached", "cached_or_blank"):
                    raise ValueError("formula_policy: use reject, cached ou cached_or_blank")
                formats = job.setdefault("column_formats", {})
                require(formats, dict, "column_formats")
                if any(type(k) is not str or type(v) is not str or not re.fullmatch(r"0+", v) for k, v in formats.items()):
                    raise ValueError("column_formats: nomes originais -> máscara de zeros, ex. '000000'")
            if section == "mdb-to-csv":
                job.setdefault("mdb_architecture", "x86")
                if job["mdb_architecture"] not in ("x86", "x64"):
                    raise ValueError("mdb_architecture: use x86 ou x64")
                job.setdefault("mdb_providers", ["Microsoft.Jet.OLEDB.4.0", "Microsoft.ACE.OLEDB.12.0", "Microsoft.ACE.OLEDB.16.0"])
                providers = job["mdb_providers"]
                if type(providers) is not list or not providers or any(type(p) is not str or not re.fullmatch(r"Microsoft\.(Jet|ACE)\.OLEDB\.[0-9]+\.0", p) for p in providers):
                    raise ValueError("mdb_providers: lista de provedores Jet/ACE OLEDB")
            if section == "metadata-builder":
                output = text(job.get("output_filename"), "output_filename")
                if Path(output).name != output or "\\" in output or Path(output).suffix.lower() != ".csv":
                    raise ValueError("output_filename deve ser nome simples .csv")
                job["output_filename"] = output_filename(job.get("prefix", "") + Path(output).stem, ".csv")
                _metadata_options(job)
    # State/logs must not overlap data output directories.
    destinations = [j["final_path"] for sec in CONVERTERS for j in config[sec]]
    for destination in destinations:
        if within(settings["history_path"], destination) or within(settings["log_path"], destination):
            raise ValueError("Histórico/logs devem ficar fora das pastas finais de dados")
    for job in config["metadata-builder"]:
        target = Path(job["final_path"]) / job["output_filename"]
        if canonical(target) in {canonical(settings["history_path"]), canonical(path)} or within(target, settings["log_path"]):
            raise ValueError("Destino dos metadados conflita com configuração, histórico ou logs")
    config["config_path"] = str(path)
    return config


def _metadata_options(job):
    if "schema_name" in job:
        text(job["schema_name"], "metadata-builder.schema_name")
    require(job.setdefault("recursive", True), bool, "metadata-builder.recursive")
    require(job.setdefault("allow_empty", False), bool, "metadata-builder.allow_empty")
    if require(job.setdefault("sample_bytes", 50_000), int, "metadata-builder.sample_bytes") < 1:
        raise ValueError("metadata-builder.sample_bytes deve ser positivo")
    extensions = require(job.setdefault("extensions", [".csv", ".txt"]), list, "metadata-builder.extensions")
    if not extensions or any(type(ext) is not str or ext.lower() not in (".csv", ".txt") for ext in extensions):
        raise ValueError("metadata-builder.extensions aceita .csv e .txt")
    job["extensions"] = [ext.lower() for ext in extensions]
    if "output_encoding" in job and encoding(job["output_encoding"]) not in ("utf-8", "utf-8-sig"):
        raise ValueError("metadata-builder.output_encoding aceita utf-8 ou utf-8-sig")
    for key in ("txt_formats", "overrides"):
        require(job.setdefault(key, []), list, key)
    for fmt in job["txt_formats"]:
        require(fmt, dict, "txt_formats")
        unknown(fmt, {"file_pattern", "encoding", "delimiter", "has_header", "fields"}, "txt_formats")
        text(fmt.get("file_pattern"), "file_pattern")
        encoding(fmt.get("encoding"))
        delimiter(fmt.get("delimiter"))
        require(fmt.get("has_header"), bool, "has_header")
        if "fields" in fmt:
            fields = fmt["fields"]
            if type(fields) is not list or not fields or any(type(f) is not str or not f.strip() for f in fields) or len(set(fields)) != len(fields):
                raise ValueError("fields: lista de nomes únicos não vazios")
        if not fmt["has_header"] and not fmt.get("fields"):
            raise ValueError("TXT sem cabeçalho exige fields")
    for override in job["overrides"]:
        require(override, dict, "overrides")
        unknown(override, {"file_pattern", "columns"}, "override")
        text(override.get("file_pattern"), "file_pattern")
        require(override.get("columns"), dict, "columns")
        for column, rule in override["columns"].items():
            text(column, "column")
            require(rule, dict, "column override")
            unknown(rule, {"type", "nullable", "date_format"}, "column override")
            if "type" in rule:
                text(rule["type"], "type")
                if rule["type"] not in TYPES:
                    raise ValueError(f"Tipo inválido: {rule['type']}")
            if "nullable" in rule:
                require(rule["nullable"], bool, "nullable")
            if "date_format" in rule:
                text(rule["date_format"], "date_format")
