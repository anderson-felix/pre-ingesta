"""Descoberta determinística e exclusão dos artefatos da aplicação."""

import fnmatch
import glob
import re
from pathlib import Path

from .common import canonical, mes_ref, month_pattern, valid_mes_ref, within
from .config import CONVERTERS
from .paths import absolute_path, has_glob

EXTENSIONS = {
    "csv-encoding-conversor": {".csv"}, "xlsx-to-csv": {".xlsx", ".xls"},
    "mdb-to-csv": {".mdb"}, "txt-tunnel": {".txt"},
}


def temporary(path):
    return any(p.startswith(("~$", ".preingesta-")) or p.lower().endswith((".tmp", ".lock", ".partial", ".staging")) for p in Path(path).parts)


def metadata_paths(config):
    return ({canonical(Path(j["final_path"]) / j["output_filename"]) for j in config["metadata-builder"]}
            | set(config.get("_previous_metadata_paths", [])))


def excluded(path, config, data_outputs=False):
    if temporary(path) or canonical(path) in metadata_paths(config):
        return True
    if config.get("config_path") and canonical(path) == canonical(config["config_path"]):
        return True
    settings = config["settings"]
    if canonical(path) == canonical(settings["history_path"]) or within(path, settings["log_path"]):
        return True
    return data_outputs and any(within(path, j["final_path"]) for sec in CONVERTERS for j in config[sec])


def _file_for_month(path, job, month):
    stem = path.stem
    separator = job.get("mes_ref_separator", "_")
    match = re.search(month_pattern(job), stem)
    if match and valid_mes_ref(match.group("mes_ref")):
        start, end = match.span("mes_ref")
        stem = stem[:start] + month + stem[end:]
    else:
        # Aceita o caminho legado BASE_YYYYMM ao mudar o separador na configuração.
        base, marker, old_month = stem.rpartition("_")
        if separator != "_" and "mes_ref_regex" not in job and marker and valid_mes_ref(old_month):
            stem = base
        stem = stem.removesuffix(separator) + separator + month
    return path.with_name(stem + path.suffix)


def monthly_path(path, job, month):
    """Compõe o nome mensal de um arquivo ou padrão, preservando a pasta e a extensão."""
    if "{mes_ref}" in path.name:
        return path.with_name(path.name.replace("{mes_ref}", month))
    if has_glob(path.name):
        return path
    return _file_for_month(path, job, month)


def _monthly_glob(path, job, month):
    if has_glob(path.name):
        return monthly_path(path, job, month)
    # Só a competência pode virar curinga em um nome-base literal.
    name = monthly_path(path, job, "{mes_ref}").name
    return path.with_name(glob.escape(name).replace("{mes_ref}", month))


def belongs_to_other_month(success, job, month):
    """Reconhece saídas do mesmo job deixadas no destino por outro fechamento."""
    previous = success.get("effective_config", {})
    if not month or not job or not previous.get("have_mes_ref") or not job.get("have_mes_ref"):
        return False
    if canonical(previous["final_path"]) != canonical(job["final_path"]):
        return False
    source = Path(success["source"])
    try:
        old_month = mes_ref(success.get("source_name") or source, previous)
    except ValueError:
        return False
    if old_month == month:
        return False
    if canonical(previous["source_path"]) == canonical(job["source_path"]):
        return True
    # Históricos anteriores podem ter gravado o caminho literal, já com a competência.
    pattern = monthly_path(Path(job["source_path"]), job, old_month)
    return canonical(source.parent) == canonical(pattern.parent) and fnmatch.fnmatch(source.name, pattern.name)


def _matching_files(pattern, processor, *, recursive_directory=True, literal=False):
    if pattern.is_dir():
        candidates = pattern.rglob("*") if recursive_directory else pattern.iterdir()
    elif not literal and has_glob(pattern):
        candidates = (Path(p) for p in glob.iglob(str(pattern), recursive=True))
    else:
        candidates = [pattern]
    for path in candidates:
        if path.suffix.lower() in EXTENSIONS[processor] and path.is_file():
            yield path


def discover(job, processor, config, *, warn=None):
    pattern = Path(job["source_path"])
    literal = not has_glob(pattern)
    month = config["settings"].get("mes_ref") if job.get("have_mes_ref") else None
    if month and not pattern.is_dir():
        pattern = monthly_path(pattern, job, month) if literal else _monthly_glob(pattern, job, month)
    found = {}
    for path in _matching_files(pattern, processor, literal=literal):
        if month:
            try:
                candidate_month = mes_ref(path, job)
            except ValueError:
                continue
            if candidate_month != month:
                continue
        if canonical(path.parent) == canonical(job["final_path"]):
            raise ValueError(f"Origem e destino equivalentes: {path}")
        if not excluded(path, config, data_outputs=True):
            found[canonical(path)] = absolute_path(path)
    if not found and warn is not None:
        detail = f" (mes_ref={month})" if month else ""
        warn(f"Nenhuma entrada compatível encontrada: {pattern}{detail}", job)
    return [found[k] for k in sorted(found)]


def header_templates(job, processor, config, month):
    """Prefere o mês anterior mais recente e, na falta dele, o próximo disponível."""
    pattern = Path(job["source_path"])
    if not pattern.is_dir():
        pattern = _monthly_glob(pattern, job, "??????")
    choices = []
    for path in _matching_files(pattern, processor, recursive_directory=False):
        if processor == "xlsx-to-csv" and path.suffix.lower() != ".xlsx":
            continue
        try:
            ref = mes_ref(path, job)
        except ValueError:
            continue
        if ref == month:
            continue
        if excluded(path, config, data_outputs=True):
            continue
        expected = _file_for_month(path, job, month)
        choices.append(((ref > month, -int(ref) if ref < month else int(ref), canonical(path)), expected, path))
    return [(expected, path) for _, expected, path in sorted(choices)]
