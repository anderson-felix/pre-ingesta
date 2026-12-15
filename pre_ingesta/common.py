"""Contrato compartilhado, sem inferência dos valores de entrada."""

import csv
import hashlib
import json
import os
import re
import tempfile
import unicodedata
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path, PureWindowsPath

from .paths import absolute_path, path_identity

INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')

PROCESSOR_VERSIONS = {
    "csv-encoding-conversor": "1.1.0",
    "xlsx-to-csv": "1.3.0",
    "mdb-to-csv": "1.3.0",
    "txt-tunnel": "1.1.0",
}


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def canonical(path):
    return path_identity(path)


def within(path, directory):
    return Path(canonical(path)).is_relative_to(Path(canonical(directory)))


def fingerprint(path):
    stat = Path(path).stat()
    return {"mtime_ns": stat.st_mtime_ns, "size_bytes": stat.st_size}


def digest(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()


def normalize_name(value):
    text = unicodedata.normalize("NFKD", "" if value is None else str(value))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_")


def normalize_headers(headers, control_columns=()):
    if not headers or not any(str(x or "").strip() for x in headers):
        raise ValueError("Cabeçalho ausente ou sem nenhum nome utilizável")
    result, mapping, used = [], [], set()
    # Reserve future original names too: [A, A, A_2] -> [A, A_3, A_2].
    bases = [normalize_name(x) or f"coluna_{i}" for i, x in enumerate(headers, 1)]
    reserved = {b.casefold() for b in bases}
    controls = {name.casefold(): name for name in control_columns}
    for i, (original, base) in enumerate(zip(headers, bases), 1):
        name, suffix = controls.get(base.casefold(), base), 2
        if name.casefold() in used:
            if name.casefold() in controls:
                raise ValueError(f"Coluna reservada duplicada: {name}")
            while True:
                name = f"{base}_{suffix}"
                suffix += 1
                if name.casefold() not in used and name.casefold() not in reserved:
                    break
        used.add(name.casefold())
        result.append(name)
        if str(original or "") != name:
            mapping.append({"ordinal": i, "original": original, "normalized": name})
    return result, mapping


def safe_component(name):
    value = INVALID_FILENAME_CHARS.sub("_", name).rstrip(" .")
    if not value or value in {".", ".."}:
        raise ValueError(f"Nome de aba/tabela não produz nome válido: {name!r}")
    return value


def output_filename(stem, extension):
    """Limpa o nome-base completo, preservando o ponto apenas na extensão."""
    text = unicodedata.normalize("NFKD", stem)
    text = re.sub(r"[^a-zA-Z0-9_\s]", "", text)
    name = re.sub(r"\s+", "_", text.strip())
    if not name.strip("_") or PureWindowsPath(name + extension).is_reserved():
        raise ValueError(f"Nome de arquivo inválido após normalização: {stem!r}")
    return name + extension


def valid_mes_ref(value):
    return isinstance(value, str) and re.fullmatch(r"[0-9]{4}(?:0[1-9]|1[0-2])", value) is not None


def month_pattern(job):
    if "mes_ref_regex" in job:
        return job["mes_ref_regex"]
    return re.escape(job.get("mes_ref_separator", "_")) + r"(?P<mes_ref>[0-9]{6})$"


def mes_ref(source, job):
    if not job.get("have_mes_ref", False):
        return None
    stem = Path(source).stem
    matches = list(re.finditer(month_pattern(job), stem))
    if "mes_ref_regex" in job and len(matches) != 1:
        raise ValueError(f"mes_ref_regex deve encontrar exatamente uma competência: {stem}")
    value = matches[0].group("mes_ref") if matches else None
    if not valid_mes_ref(value):
        raise ValueError(f"Competência inválida em {Path(source).name}: esperado YYYYMM conforme a configuração do job")
    return value


def selected_names(available, requested, *, case_sensitive=True):
    available = list(available)
    if requested == ["*"]:
        result = sorted(available)
    else:
        if not case_sensitive:
            by_name = {name.casefold(): name for name in available}
            requested = [by_name.get(name.casefold(), name) for name in requested]
            if len(set(requested)) != len(requested):
                raise ValueError("Tabela MDB selecionada mais de uma vez")
        missing = [x for x in requested if x not in available]
        if missing:
            raise ValueError(f"Abas/tabelas inexistentes: {missing}; disponíveis: {available}")
        result = list(requested)
    if not result:
        raise ValueError("Nenhuma aba/tabela de usuário disponível")
    return result


def csv_rows(stream, delimiter=","):
    reader = csv.reader(stream, delimiter=delimiter, strict=True)
    try:
        header = next(reader)
    except StopIteration:
        raise ValueError("Arquivo sem cabeçalho") from None

    def records():
        for row in reader:
            if len(row) != len(header):
                raise ValueError(f"Linha física {reader.line_num}: {len(row)} campos, esperado {len(header)}")
            yield row

    return header, records()


def write_converted(target, header, rows, source, job, settings):
    expected = {settings["source_filename_column"]: Path(source).name}
    ref = mes_ref(source, job)
    if ref is not None:
        expected[settings["mes_ref_column"]] = ref
    names, mapping = normalize_headers(header, expected)
    existing = {name: names.index(name) for name in expected if name in names}
    business = [i for i, name in enumerate(names) if name not in expected]
    final_header = [names[i] for i in business] + list(expected)
    count = 0
    with open(target, "w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream, delimiter=",", quoting=csv.QUOTE_ALL, lineterminator="\n")
        writer.writerow(final_header)
        for row in rows:
            if len(row) != len(header):
                raise ValueError(f"Registro {count + 1}: quantidade de campos incompatível")
            row = ["" if x is None else str(x) for x in row]
            for name, index in existing.items():
                if row[index] != expected[name]:
                    raise ValueError(f"Conflito na coluna reservada {name}, registro {count + 1}")
            writer.writerow([row[i] for i in business] + list(expected.values()))
            count += 1
        stream.flush()
        os.fsync(stream.fileno())
    return {"record_count": count, "header_mapping": mapping, "headers": final_header,
            "control_columns": list(expected)}


def atomic_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp = tempfile.mkstemp(prefix=".preingesta-", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="") as stream:
            json.dump(value, stream, indent=2, ensure_ascii=False)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp, path)
    finally:
        Path(temp).unlink(missing_ok=True)


@contextmanager
def locks(paths, run_id):
    """O_EXCL on the shared filesystem; a crash leaves an explicit stale lock."""
    acquired = []
    try:
        unique = {canonical(p): absolute_path(p) for p in paths}
        for path in sorted(unique.values(), key=canonical):
            path.parent.mkdir(parents=True, exist_ok=True)
            try:
                fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            except FileExistsError:
                raise RuntimeError(f"Execução concorrente ou lock residual: {path}. Consulte recuperação no README.") from None
            acquired.append(path)
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                json.dump({"run_id": run_id, "pid": os.getpid(), "created_utc": utc_now()}, stream)
        yield
    finally:
        for path in reversed(acquired):
            path.unlink(missing_ok=True)
