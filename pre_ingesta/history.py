"""Histórico versionado: falhas nunca apagam o último sucesso."""

import json
import copy
from pathlib import Path

from .common import PROCESSOR_VERSIONS, atomic_json, canonical, digest, utc_now
from .config import invalid_constant, no_duplicates

HISTORY_VERSION = 1


def identity(processor, job, source):
    return digest({"processor": processor, "job_id": job["id"], "source": canonical(source)})


def signature(processor, job, settings):
    output_settings = {k: settings[k] for k in ("output_encoding", "output_delimiter", "source_filename_column", "mes_ref_column")}
    return digest({"processor": processor, "processor_version": PROCESSOR_VERSIONS[processor], "job": job, "settings": output_settings})


class History:
    def __init__(self, path):
        self.path = Path(path)
        if self.path.exists():
            try:
                self.data = json.loads(self.path.read_text(encoding="utf-8"), object_pairs_hook=no_duplicates, parse_constant=invalid_constant)
                if self.data["version"] != HISTORY_VERSION or not isinstance(self.data["entries"], dict):
                    raise ValueError("versão/estrutura inválida")
                for entry in self.data["entries"].values():
                    if not isinstance(entry, dict) or "last_attempt" not in entry:
                        raise ValueError("entrada inválida")
                    if not isinstance(entry["last_attempt"], dict) or entry["last_attempt"].get("status") not in {"success", "failed"}:
                        raise ValueError("última tentativa inválida")
                    success = entry.get("last_success")
                    if success and not all(k in success for k in ("source", "mtime_ns", "size_bytes", "config_signature", "outputs", "status")):
                        raise ValueError("registro de sucesso inválido")
                    if success and (success["status"] != "success" or type(success["mtime_ns"]) is not int or type(success["size_bytes"]) is not int):
                        raise ValueError("atributos do sucesso inválidos")
                    for record in (success, entry.get("pending_publication")):
                        if record is not None and (not isinstance(record, dict) or type(record.get("outputs")) is not list or not record["outputs"]):
                            raise ValueError("conjunto de saídas inválido")
                        if record and any(not isinstance(o, dict) or type(o.get("path")) is not str for o in record["outputs"]):
                            raise ValueError("caminho de saída inválido")
                if type(self.data.get("metadata_outputs", [])) is not list or any(type(p) is not str for p in self.data.get("metadata_outputs", [])):
                    raise ValueError("registro de metadados inválido")
                # Older Windows runs could store the extended UNC prefix in
                # their identity hash. Preserve attempts/successes and rekey
                # from recorded provenance, never adopt an unrelated output.
                migrated = {}
                for old_key, entry in self.data["entries"].items():
                    if entry.pop("headers_retired", False):
                        entry["outputs_retired"] = True
                    if "released_headers" in entry:
                        entry["released_outputs"] = entry.pop("released_headers")
                    record = entry["last_attempt"]
                    if all(record.get(k) for k in ("processor", "job_id", "source")):
                        key = identity(record["processor"], {"id": record["job_id"]}, record["source"])
                    else:
                        key = old_key
                    if key in migrated:
                        raise ValueError("identidades equivalentes duplicadas no histórico; requer conciliação manual")
                    migrated[key] = entry
                self.data["entries"] = migrated
            except (ValueError, KeyError, TypeError) as exc:
                raise ValueError(f"Histórico corrompido/incompatível: {path}: {exc}") from exc
        else:
            self.data = {"version": HISTORY_VERSION, "entries": {}}

    def entry(self, key):
        return self.data["entries"].get(key, {})

    def reason(self, key, attrs, sig, expected):
        entry = self.entry(key)
        if entry.get("pending_publication"):
            return "publicação anterior pendente de recuperação"
        if entry.get("released_outputs") or entry.get("outputs_retired"):
            return "reativação de saídas anteriores"
        success = entry.get("last_success")
        if not success:
            return "nova tentativa após falha" if entry else "primeiro processamento"
        if success["mtime_ns"] != attrs["mtime_ns"]:
            return "modificação da origem alterada"
        if success["size_bytes"] != attrs["size_bytes"]:
            return "tamanho da origem alterado"
        if success["config_signature"] != sig:
            return "configuração/versão do processador alterada"
        if {canonical(o["path"]) for o in success["outputs"]} != {canonical(p) for p in expected}:
            return "seleção efetiva de saídas alterada"
        if not all(Path(p).is_file() for p in expected):
            return "saída ausente"
        # Detect externally modified outputs too, when attributes are recorded.
        from .common import fingerprint
        if any(o.get("fingerprint") and o["fingerprint"] != fingerprint(o["path"]) for o in success["outputs"]):
            return "saída modificada externamente"
        return None

    def record(self, key, attempt, *, legacy_paths=()):
        before = copy.deepcopy(self.data)
        entry = self.data["entries"].setdefault(key, {})
        attempt["processed_utc"] = utc_now()
        entry["last_attempt"] = attempt
        if attempt["status"] == "success":
            # Permite reativar uma seleção anterior apenas se o arquivo ainda
            # corresponder à publicação deste job e desta origem.
            if legacy_paths or entry.get("legacy_paths"):
                active = {canonical(o["path"]) for o in attempt["outputs"]}
                paths = set(entry.get("legacy_paths", [])) | set(legacy_paths)
                entry["legacy_paths"] = sorted(p for p in paths if canonical(p) not in active)
                fingerprints = entry.setdefault("legacy_fingerprints", {})
                for output in entry.get("last_success", {}).get("outputs", []):
                    if output["path"] in legacy_paths and output.get("fingerprint"):
                        fingerprints[canonical(output["path"])] = output["fingerprint"]
                for path in active:
                    fingerprints.pop(path, None)
            entry["last_success"] = attempt.copy()
            entry.pop("pending_publication", None)
            entry.pop("outputs_retired", None)
            entry.pop("released_outputs", None)
        try:
            atomic_json(self.path, self.data)
        except Exception:
            self.data = before
            raise

    def pending(self, key, value, attempt, *, output_claims=None):
        before = copy.deepcopy(self.data)
        entry = self.data["entries"].setdefault(key, {})
        entry.setdefault("last_attempt", attempt)
        entry["pending_publication"] = value
        for old_key, paths in (output_claims or {}).items():
            old = self.entry(old_key)
            old["released_outputs"] = sorted(set(old.get("released_outputs", [])) | paths)
        if entry.get("released_outputs"):
            entry["released_outputs"] = sorted(set(entry["released_outputs"]) - {canonical(o["path"]) for o in value["outputs"]})
        try:
            atomic_json(self.path, self.data)
        except Exception:
            self.data = before
            raise

    def register_metadata(self, path):
        before = copy.deepcopy(self.data)
        paths = self.data.setdefault("metadata_outputs", [])
        if canonical(path) not in paths:
            paths.append(canonical(path))
            try:
                atomic_json(self.path, self.data)
            except Exception:
                self.data = before
                raise

    @staticmethod
    def owned_outputs(entry):
        published = [] if entry.get("outputs_retired") else entry.get("last_success", {}).get("outputs", [])
        outputs = published + entry.get("pending_publication", {}).get("outputs", [])
        if entry.get("released_outputs"):
            released = set(entry["released_outputs"])
            return [o for o in outputs if canonical(o["path"]) not in released]
        return outputs

    def retire_outputs(self, key, *, legacy_paths=()):
        before = copy.deepcopy(self.data)
        entry = self.entry(key)
        entry["outputs_retired"] = True
        entry.pop("pending_publication", None)
        entry.pop("released_outputs", None)
        if legacy_paths:
            entry["legacy_paths"] = sorted(set(entry.get("legacy_paths", [])) | set(legacy_paths))
        try:
            atomic_json(self.path, self.data)
        except Exception:
            self.data = before
            raise

    def owners(self):
        result = {}
        for key, entry in self.data["entries"].items():
            for output in self.owned_outputs(entry):
                owner = result.setdefault(canonical(output["path"]), key)
                if owner != key:
                    raise ValueError(f"Histórico contém donos conflitantes: {output['path']}")
        return result
