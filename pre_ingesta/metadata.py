"""Gerador do notebook metadata-builder, com parâmetros do job e leitura em blocos."""

import csv
import fnmatch
import os
import re
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

import chardet
import pandas as pd

from .common import canonical, fingerprint, month_pattern, output_filename, valid_mes_ref
from .discovery import excluded
from .paths import absolute_path

COLUMNS = ["TableSchemaOrPath", "TableOrFileName", "ColumnName", "DataType", "OrdinalPosition", "IsNullable"]
INTEGER = re.compile(r"[+-]?(?:0|[1-9][0-9]*)\Z")
NUMBER = re.compile(r"[+-]?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?\Z")
ISO_DATE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}(?:T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]+)?(?:Z|[+-][0-9]{2}:[0-9]{2})?)?\Z")
BOOLEANOS = {"true", "false", "1", "0", "yes", "no", "sim", "não", "nao"}
CHUNK_ROWS = 50_000


def limpar_nome_coluna(texto):
    texto = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"[^a-zA-Z0-9_]", "", texto.replace(" ", "_").replace("-", "_"))
    return re.sub(r"_+", "_", texto).strip("_")


def detectar_encoding(filepath, sample_bytes):
    with filepath.open("rb") as stream:
        return chardet.detect(stream.read(sample_bytes))["encoding"] or "utf-8"


def detectar_separador(filepath, encoding):
    with filepath.open(encoding=encoding, errors="ignore", newline="") as stream:
        sample = stream.read(4096)
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def validate_override(name, values, rule):
    dtype = rule.get("type")
    if dtype in (None, "String"):
        return
    for value in values:
        if dtype == "Boolean":
            valid = value.lower() in BOOLEANOS
        elif dtype == "Integer":
            valid = INTEGER.fullmatch(value) and -(2**31) <= int(value) < 2**31
        elif dtype == "Float":
            mantissa = value.lstrip("+-").lower().split("e")[0]
            valid = NUMBER.fullmatch(value) and len(re.sub(r"[^0-9]", "", mantissa)) <= 15
        else:
            try:
                if rule.get("date_format"):
                    datetime.strptime(value, rule["date_format"])
                elif not ISO_DATE.fullmatch(value):
                    raise ValueError
                else:
                    datetime.fromisoformat(value.replace("Z", "+00:00"))
                valid = True
            except ValueError:
                valid = False
        if not valid:
            raise ValueError(f"Valor incompatível com override {name}={dtype}: {value!r}")


class ColumnEvidence:
    """Aplica os testes da série do notebook a todos os blocos da mesma coluna."""

    def __init__(self, name, rule):
        self.name, self.rule = name, rule
        self.nullable = False
        self.first_value = None
        self.possible = {"Boolean", "Integer", "Float", "DateTime"}

    def add(self, serie):
        self.nullable |= bool(serie.isna().any() or serie.eq("").any())
        values = serie[serie.notna() & serie.ne("")]
        if values.empty:
            return
        if self.rule.get("type"):
            validate_override(self.name, values, self.rule)
            return
        if "Boolean" in self.possible and not values.str.lower().isin(BOOLEANOS).all():
            self.possible.discard("Boolean")
        if "Integer" in self.possible:
            try:
                values.astype(int)
            except (ValueError, OverflowError):
                self.possible.discard("Integer")
        if "Float" in self.possible:
            try:
                values.str.replace(",", ".", regex=False).astype(float)
            except (ValueError, OverflowError):
                self.possible.discard("Float")
        if "DateTime" in self.possible:
            # O pandas infere o formato a partir do primeiro valor da coluna inteira.
            dates = values if self.first_value is None else pd.concat([pd.Series([self.first_value]), values])
            try:
                with warnings.catch_warnings():
                    warnings.filterwarnings("ignore", message="Could not infer format", category=UserWarning)
                    pd.to_datetime(dates, format=self.rule.get("date_format"))
            except (ValueError, OverflowError):
                self.possible.discard("DateTime")
        if self.first_value is None:
            self.first_value = values.iloc[0]

    def result(self):
        if self.rule.get("nullable") is False and self.nullable:
            raise ValueError(f"Coluna {self.name} tem valores vazios mas nullable=false")
        if "type" in self.rule:
            dtype = self.rule["type"]
        elif self.first_value is None:
            dtype = "String"
        else:
            dtype = next((t for t in ("Boolean", "Integer", "Float", "DateTime") if t in self.possible), "String")
        nullable = self.rule.get("nullable", self.nullable)
        return dtype, int(nullable)


def file_rules(job, relative, headers, control_columns):
    rules = {}
    for override in job["overrides"]:
        if fnmatch.fnmatchcase(relative, override["file_pattern"]):
            for name, rule in override["columns"].items():
                if name not in headers:
                    raise ValueError(f"Override de coluna inexistente: {relative}: {name}")
                if name in rules:
                    raise ValueError(f"Overrides sobrepostos para {relative}: {name}")
                rules[name] = rule
    if control_columns:
        for name in control_columns:
            if name in headers:
                if name in rules and rules[name].get("type", "String") != "String":
                    raise ValueError(f"Coluna de controle exige tipo String: {name}")
                rules[name] = {"type": "String"} | rules.get(name, {})
    return rules


def catalog_name(path, source_job, selector, source_name=None):
    if source_job is None:
        # Arquivos externos não têm job no histórico. Reconhece o sufixo mensal convencional.
        match = re.fullmatch(r"(.+)[_ ]([0-9]{6})", path.stem)
        if match and valid_mes_ref(match[2]):
            return output_filename(match[1], path.suffix)
        return output_filename(path.stem, path.suffix)
    if not source_job.get("have_mes_ref"):
        return output_filename(path.stem, path.suffix)

    prefix = source_job.get("prefix", "")
    if selector is not None:
        return output_filename(prefix + selector, path.suffix)

    # A regex e o separador mensal descrevem o nome original, antes da limpeza.
    stem = Path(source_name).stem if source_name else path.stem.removeprefix(prefix)
    match = re.search(month_pattern(source_job), stem)
    if match is None or not valid_mes_ref(match.group("mes_ref")):
        return output_filename(path.stem, path.suffix)
    start, end = match.span("mes_ref")
    left, right = stem[:start], stem[end:]
    separator = source_job.get("mes_ref_separator", "_")
    if left:
        left = left.removesuffix(separator) if left.endswith(separator) else left.rstrip(" _.-")
    else:
        right = right.removeprefix(separator) if right.startswith(separator) else right.lstrip(" _.-")
    return output_filename(prefix + left + right, path.suffix)


def processar_arquivo(path, relative, schema, table_name, job, converted, fmt, **read_options):
    if fmt and not fmt["has_header"]:
        read_options.update(header=None, names=fmt["fields"])
    evidence = None
    with pd.read_csv(path, dtype=str, keep_default_na=False, chunksize=CHUNK_ROWS, **read_options) as chunks:
        for frame in chunks:
            if evidence is None:
                if fmt and "fields" in fmt and list(frame.columns) != fmt["fields"]:
                    raise ValueError(f"Cabeçalho TXT não corresponde a fields: {relative}")
                headers = [limpar_nome_coluna(col) for col in frame.columns]
                rules = file_rules(job, relative, headers, converted)
                evidence = [ColumnEvidence(h, rules.get(h, {})) for h in headers]
            for item, (_, serie) in zip(evidence, frame.items()):
                item.add(serie)
    records = []
    for ordinal, item in enumerate(evidence or [], 1):
        dtype, nullable = item.result()
        records.append([schema, table_name, item.name, dtype, ordinal, nullable])
    return records


def catalog_path(path, root, job):
    base = root.parent if len(job["source_paths"]) > 1 else root
    return path.relative_to(base)


def inspect_file(path, root, job, source_job, selector, converted, source_name=None, pipe_txt=False):
    location = catalog_path(path, root, job)
    relative = location.as_posix()
    schema = job.get("schema_name", location.parent.as_posix())
    table_name = catalog_name(path, source_job, selector, source_name)
    if path.suffix.lower() == ".txt":
        matches = [f for f in job["txt_formats"] if fnmatch.fnmatchcase(relative, f["file_pattern"])]
        if len(matches) > 1:
            raise ValueError(f"Mais de um txt_formats compatível: {relative}")
        if matches:
            fmt = matches[0]
            if converted is not None:
                fmt = fmt | {"has_header": True}
            return processar_arquivo(path, relative, schema, table_name, job, converted, fmt,
                                     sep="|" if pipe_txt else fmt["delimiter"], encoding=fmt["encoding"])

    detected = detectar_encoding(path, job["sample_bytes"])
    sep = "|" if pipe_txt else detectar_separador(path, detected)
    encodings = ["utf-8", "utf-8-sig", "cp1252", "latin-1", detected]
    if detected.upper().startswith(("UTF-16", "UTF-32")):
        encodings.insert(0, detected)
    for enc in dict.fromkeys(encodings):
        try:
            return processar_arquivo(path, relative, schema, table_name, job, converted, None, encoding=enc, sep=sep)
        except UnicodeDecodeError:
            continue
    return processar_arquivo(path, relative, schema, table_name, job, converted, None, encoding=detected,
                             encoding_errors="replace", sep=sep)


def scope_files(root, config, job, eligible):
    if not root.is_dir():
        raise ValueError(f"Raiz dos metadados não existe: {root}")
    candidates = root.rglob("*") if job["recursive"] else root.iterdir()
    return sorted((p for p in candidates if p.suffix.lower() in job["extensions"]
                   and not p.stem.startswith("FileMetadata") and (eligible is None or canonical(p) in eligible)
                   and p.is_file() and not excluded(p, config) and canonical(p) not in config.get("_legacy_data_paths", ())), key=canonical)


def catalog_files(roots, config, job, eligible):
    files = {}
    for root in roots:
        for path in scope_files(root, config, job, eligible):
            files.setdefault(canonical(path), (path, root))
    return files


def catalog_roots(job):
    # Uma raiz específica tem precedência quando as pastas se sobrepõem.
    return sorted(map(absolute_path, job["source_paths"]), key=lambda p: -len(p.parts))


def build(job, config, temp, publications, confirmed, partial):
    roots = catalog_roots(job)
    eligible = confirmed if partial else None
    files = catalog_files(roots, config, job, eligible)
    before = {key: fingerprint(path) for key, (path, _) in files.items()}
    records, unreadable = {}, []
    for key, (path, root) in files.items():
        try:
            records[key] = list(inspect_file(path, root, job, *publications.get(key, (None, None, None))))
        except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError, OSError) as exc:
            unreadable.append(f"{path}: {exc}")
    if partial or unreadable:
        records = {key: rows for key, rows in records.items() if key in confirmed}
        if any(before[key] != confirmed[key] for key in records):
            raise ValueError("Arquivo alterado após a confirmação da publicação; versão anterior preservada")
    rows = [row for file_rows in records.values() for row in file_rows]
    if not rows and (not job["allow_empty"] or files or partial):
        reason = "Nenhum CSV/TXT legível com publicação confirmada" if partial or unreadable else "Nenhum CSV/TXT final encontrado"
        raise ValueError(f"{reason} em {', '.join(map(str, roots))}" + ("; " + "; ".join(unreadable) if unreadable else ""))
    settings = config["settings"]
    with open(temp, "w", encoding=job.get("output_encoding", settings["output_encoding"]), newline="") as stream:
        writer = csv.writer(stream, delimiter=settings["output_delimiter"], quoting=csv.QUOTE_NONE)
        writer.writerow(COLUMNS)
        for row in rows:
            try:
                writer.writerow(row)
            except csv.Error as exc:
                raise ValueError(
                    f"Metadados de {row[0]!r}/{row[1]!r} contêm vírgula, aspas duplas ou quebra de linha "
                    "em um campo que precisa ser gravado sem aspas."
                ) from exc
        stream.flush()
        os.fsync(stream.fileno())
    after_files = catalog_files(roots, config, job, eligible)
    if before != {key: fingerprint(path) for key, (path, _) in after_files.items()}:
        raise ValueError("Arquivos finais mudaram durante a leitura dos metadados; versão anterior preservada")
    return {"status": "partial" if partial or unreadable else "success", "files": len(records),
            "columns": len(rows), "unreadable": unreadable}
