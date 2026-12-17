"""Orquestração local: preflight global, staging por fonte e publicação recuperável."""

import hashlib
import json
import os
import shutil
import tempfile
import uuid
from pathlib import Path

from . import metadata
from .common import PROCESSOR_VERSIONS, atomic_json, canonical, digest, fingerprint, locks, mes_ref, safe_component, utc_now, within
from .config import CONVERTERS, load_config
from .converters import MdbBackend, plan, prepare, prepare_headers
from .discovery import belongs_to_other_month, discover, header_templates, metadata_paths, monthly_path
from .history import History, identity, signature


def output_scope(processor, job):
    """Os catálogos CSV e TXT podem ler a mesma pasta de forma independente."""
    return job["final_path"], ".txt" if processor == "txt-tunnel" else ".csv"


def deselected_monthly_outputs(record, job, outputs):
    """Preserva as competências anteriores das tabelas que continuam selecionadas."""
    previous = record["effective_config"]
    if any(previous.get(k) != job.get(k) for k in ("prefix", "mes_ref_separator")):
        return outputs
    tabs = job.get("tabs", ["*"])
    if tabs == ["*"]:
        return []
    if record["processor"] == "mdb-to-csv":
        selected = {name.casefold() for name in tabs}
        return [o for o in outputs if o["selector"].casefold() not in selected]
    return [o for o in outputs if o["selector"] not in tabs]


def legacy_tab_output(output, record):
    """Reconhece exclusivamente o nome arquivo__aba.csv comprovado pelo histórico."""
    selector = output.get("selector")
    if not selector or record.get("processor") not in ("xlsx-to-csv", "mdb-to-csv"):
        return False
    job = record["effective_config"]
    stem = Path(record.get("source_name") or record["source"]).stem
    name = job.get("prefix", "") + stem + "__" + safe_component(selector) + ".csv"
    return canonical(Path(job["final_path"]) / name) == canonical(output["path"])


def renamed_output(old, record, outputs):
    """Reconhece o nome anterior à limpeza para a mesma origem e seleção."""
    selector = old.get("selector")
    if not any(o["selector"] == selector for o in outputs):
        return False
    job = record["effective_config"]
    source = Path(record.get("source_name") or record["source"])
    stem, extension = source.stem, ".txt" if record["processor"] == "txt-tunnel" else ".csv"
    if selector is not None:
        month = mes_ref(source, job)
        stem = safe_component(selector) + (job.get("mes_ref_separator", "_") + month if month else "")
    name = job.get("prefix", "") + stem + extension
    return canonical(Path(job["final_path"]) / name) == canonical(old["path"])


class Runner:
    def __init__(self, config, mdb_backend=None):
        self.config = config
        self.settings = config["settings"]
        self.backend = mdb_backend or MdbBackend()
        self.run_id = str(uuid.uuid4())
        self.history = None
        self.log_file = None
        self.blocked_scopes = set()
        self.confirmed_keys = set()
        self.inactive_paths = {}
        self.superseded_outputs = []
        self.summary = {"run_id": self.run_id, "status": "success", "found": 0,
                        "first_processed": 0, "reprocessed": 0, "skipped": 0,
                        "failures": [], "warnings": [], "files": [], "outputs": [], "metadata": [],
                        "history_path": self.settings["history_path"], "log_path": self.settings["log_path"]}

    def event(self, stage, message, job=None, source=None, **details):
        record = {"utc": utc_now(), "run_id": self.run_id, "stage": stage, "message": message,
                  "job_id": job.get("id") if job else None, "source": str(source) if source else None} | details
        with self.log_file.open("a", encoding="utf-8") as stream:
            stream.write(json.dumps(record, ensure_ascii=False) + "\n")
        print(f"[{stage}] {record['job_id'] or '-'} {source or ''}: {message}")

    def fail(self, stage, exc, job=None, source=None, processor=None, key=None, attrs=None, sig=None, outputs=None, operation=None):
        failure = {"stage": stage, "job_id": job.get("id") if job else None,
                   "source": str(source) if source else None, "error": str(exc),
                   "operation": operation, "exception_type": type(exc).__name__,
                   "winerror": getattr(exc, "winerror", None), "error_path": getattr(exc, "filename", None)}
        self.summary["failures"].append(failure)
        self.summary["status"] = "failed"
        self.event(stage, str(exc), job, source, status="failed", operation=operation,
                   exception_type=failure["exception_type"], winerror=failure["winerror"], error_path=failure["error_path"])
        if job and stage != "metadata":
            self.blocked_scopes.add(output_scope(processor, job))
        if key:
            self.history.record(key, self.attempt(processor, job, source, attrs, sig, "failed", outputs or [], error=str(exc), stage=stage))

    def attempt(self, processor, job, source, attrs, sig, status, outputs, **extra):
        return {"run_id": self.run_id, "job_id": job["id"], "processor": processor,
                "processor_version": PROCESSOR_VERSIONS[processor], "source": canonical(source), "source_name": source.name,
                "config_signature": sig, "effective_config": job, "status": status,
                "outputs": outputs, "error": None} | (attrs or {}) | extra

    def warn(self, message, job=None):
        self.summary["warnings"].append(message)
        self.event("warning", message, job)

    def exclude_from_catalog(self, key, record, outputs):
        if outputs:
            paths = [o["path"] for o in outputs]
            self.inactive_paths.update((canonical(p), key) for p in paths)
            self.event("config", "Saídas anteriores fora da seleção atual", record.get("effective_config"),
                       record["source"], paths=paths, status="info")

    def retain_published_month(self, processor, job, month, sig, *, headers_only=False):
        """Reutiliza uma publicação confirmada quando a origem deixou de estar disponível."""
        retained = False
        for key, entry in self.history.data["entries"].items():
            success = entry.get("last_success", {})
            pending = entry.get("pending_publication", {})
            attempt = entry.get("last_attempt", {})
            if (pending and not pending.get("header_template") and attempt.get("job_id") == job["id"]
                    and attempt.get("processor") == processor and attempt.get("effective_config") == job
                    and mes_ref(attempt.get("source_name") or attempt["source"], job) == month):
                raise ValueError("Publicação real pendente; a recuperação exige a origem da competência")
            if (entry.get("outputs_retired") or entry.get("released_outputs") or bool(success.get("header_template")) != headers_only
                    or success.get("processor") != processor or success.get("job_id") != job["id"]):
                continue
            if (success.get("monthly_job_signature", success.get("config_signature")) != sig
                    and not (success.get("effective_config") == job and all(legacy_tab_output(o, success) for o in success["outputs"]))):
                continue
            if mes_ref(success.get("source_name") or success["source"], job) != month:
                continue
            paths = [o["path"] for o in success["outputs"]]
            if not any(Path(p).exists() for p in paths):
                continue
            reason = self.history.reason(key, success, success["config_signature"], paths)
            if reason or not all(o.get("fingerprint") for o in success["outputs"]):
                raise ValueError(f"Origem ausente e publicação anterior não confirmada: {success['source']}")
            self.confirmed_keys.add(key)
            self.summary["skipped"] += 1
            message = "Origem ausente; saída já publicada e verificada"
            self.summary["files"].append({"source": success["source"], "status": "skipped",
                                         "reason": message, **({"header_template": success["header_template"]} if headers_only else {})})
            self.event("discovery", message, job, success["source"])
            retained = True
        return retained

    def select_header_template(self, processor, job, month):
        last_error = None
        for source, template in header_templates(job, processor, self.config, month):
            try:
                attrs = fingerprint(template)
                with tempfile.TemporaryDirectory(prefix="preingesta-header-") as scratch:
                    outputs = plan(source, processor, job, scratch, self.backend, template=template)
                    prepared = prepare_headers(source, template, processor, job, outputs, scratch, self.config, self.backend)
                    headers = []
                    for output in prepared:
                        payload = Path(output.pop("temp")).read_bytes()
                        output["header_sha256"] = hashlib.sha256(payload).hexdigest()
                        headers.append((output, payload))
                if fingerprint(template) != attrs:
                    raise ValueError("Modelo alterado durante a leitura do cabeçalho")
                return source, template, attrs, outputs, headers
            except Exception as exc:
                last_error = exc
                self.event("discovery", f"Modelo de cabeçalho descartado: {exc}", job, template)
        if last_error is not None:
            raise ValueError(f"Nenhum modelo com cabeçalho utilizável para {month}: {last_error}") from last_error
        return None

    def check_output_transfer(self, old_key, processor, job, source, month, output, template):
        """Valida uma mudança de origem ou a substituição de um cabeçalho mensal."""
        old = self.history.entry(old_key)
        owner = old.get("last_success") or old.get("last_attempt", {})
        if owner.get("source") and canonical(owner["source"]) == canonical(source) and owner.get("processor") == processor:
            raise ValueError(f"ID do job alterado para uma origem já processada: {job['id']!r}; "
                             f"mantenha o ID anterior {owner.get('job_id')!r} para preservar a propriedade e reprocessar {output['path']}")
        owned = self.history.owned_outputs(old)
        target = canonical(output["path"])
        prior = [o for o in owned if canonical(o["path"]) == target and o["selector"] == output["selector"]]
        previous = owner.get("effective_config", {})
        if (prior and not old.get("pending_publication") and owner.get("processor") == processor
                and owner.get("job_id") == job["id"] and previous.get("source_path") != job["source_path"]
                and mes_ref(owner.get("source_name") or owner["source"], previous) == mes_ref(source, job)):
            if Path(output["path"]).exists():
                if template and not prior[0].get("header_sha256"):
                    raise ValueError(f"Origem ausente; saída real existente preservada: {output['path']}")
                if prior[0].get("fingerprint") != fingerprint(output["path"]):
                    raise ValueError(f"Saída anterior alterada externamente: {output['path']}")
            self.event("config", "Caminho de origem alterado para o mesmo destino", job, source,
                       previous_source=owner["source"], output=output["path"], status="info")
            return
        if (not month or processor not in ("xlsx-to-csv", "mdb-to-csv") or owner.get("processor") != processor
                or not owner.get("header_template") or owner.get("effective_config") != job
                or mes_ref(owner["source_name"], job) != month or not all(o.get("header_sha256") for o in owned)):
            raise ValueError(f"Destino pertence a outra origem/job no histórico: {output['path']}")
        if not prior or (Path(output["path"]).exists() and not any(self.matches_header(o) for o in prior)):
            raise ValueError(f"Saída de cabeçalho alterada externamente: {output['path']}")

    def preflight(self):
        tasks, seen = [], {}
        owners = self.history.owners()
        current_metadata = [canonical(Path(j["final_path"]) / j["output_filename"]) for j in self.config["metadata-builder"]]
        destinations = {p: "metadata" for p in metadata_paths(self.config)}
        if len(set(current_metadata)) != len(current_metadata):
            raise ValueError("Dois jobs de metadados tentam gravar o mesmo destino")
        for processor in CONVERTERS:
            for job in self.config[processor]:
                month = self.settings.get("mes_ref") if job.get("have_mes_ref") else None
                sig = signature(processor, job, self.settings)
                if processor == "txt-tunnel":
                    formats = [(m["source_paths"], m["recursive"], m["txt_formats"])
                               for m in self.config["metadata-builder"] if ".txt" in m["extensions"] and m["txt_formats"]]
                    sig = digest([sig, formats])
                template = None
                headers = None
                try:
                    sources = discover(job, processor, self.config)
                    if month and not sources:
                        if self.retain_published_month(processor, job, month, sig):
                            continue
                        choice = self.select_header_template(processor, job, month)
                        if choice:
                            expected, template, template_attrs, outputs, headers = choice
                            sources = [expected]
                            template_attrs["monthly_job_signature"] = sig
                            sig = digest([sig, canonical(template), [o["header_sha256"] for o, _ in headers]])
                            self.event("discovery", f"Competência {month} ausente; modelo de cabeçalho: {template}", job, expected)
                        elif self.retain_published_month(processor, job, month, sig, headers_only=True):
                            continue
                    if not sources:
                        pattern = Path(job["source_path"])
                        detail = ""
                        if month:
                            if not pattern.is_dir():
                                pattern = monthly_path(pattern, job, month)
                            detail = f" (mes_ref={month}; sem modelo de outra competência)"
                        self.warn(f"Nenhuma entrada compatível encontrada: {pattern}{detail}", job)
                except Exception as exc:
                    self.fail("discovery", exc, job, processor=processor)
                    if not self.settings["continue_on_error"]:
                        return []
                    continue
                for source in sources:
                    if template is None:
                        self.summary["found"] += 1
                    input_path = template or source
                    key = identity(processor, job, source)
                    attrs = None
                    operation = "source_fingerprint"
                    try:
                        attrs = (template_attrs | {"header_template": str(template)}) if template else fingerprint(source)
                        source_key = canonical(source)
                        if source_key in seen:
                            for earlier in tasks:
                                if canonical(earlier["source"]) == source_key:
                                    self.blocked_scopes.add(output_scope(earlier["processor"], earlier["job"]))
                            raise ValueError(f"Origem descoberta em jobs/padrões sobrepostos: {source}; job anterior={seen[source_key]}")
                        seen[source_key] = job["id"]
                        mes_ref(source, job)
                        operation = "inspect_sheets_or_tables"
                        if template is None:
                            with tempfile.TemporaryDirectory(prefix="preingesta-plan-") as scratch:
                                outputs = plan(source, processor, job, scratch, self.backend)
                        operation = "source_fingerprint_after_planning"
                        if fingerprint(input_path) != {k: attrs[k] for k in ("mtime_ns", "size_bytes")}:
                            raise ValueError("Origem alterada durante planejamento/leitura")
                        entry = self.history.entry(key)
                        operation = "validate_output_paths"
                        success = entry.get("last_success", {})
                        previous = self.history.owned_outputs(entry)
                        if template and entry.get("pending_publication") and not entry["pending_publication"].get("header_template"):
                            raise ValueError("Publicação real pendente; a recuperação exige a origem da competência")
                        expected = {canonical(o["path"]) for o in outputs}
                        pending = entry.get("pending_publication", {})
                        if pending and {canonical(o["path"]) for o in pending["outputs"]} != expected:
                            raise ValueError("Publicação pendente; recupere a seleção anterior antes de alterá-la")
                        obsolete = {o["path"]: o for o in previous if canonical(o["path"]) not in expected}
                        record = success or entry.get("last_attempt", {})
                        same_job = record.get("effective_config") == job
                        obsolete_headers = [o for o in obsolete.values() if same_job and o.get("header_sha256")
                                            and not (legacy_tab_output(o, record) or renamed_output(o, record, outputs))]
                        legacy = sorted((obsolete.keys() - {o["path"] for o in obsolete_headers})
                                        | set(pending.get("legacy_paths", [])))
                        if legacy:
                            self.event("config", f"Saídas preservadas fora do catálogo: {', '.join(legacy)}",
                                       job, source, paths=legacy, status="info")
                        output_claims = {}
                        for output in outputs:
                            target = canonical(output["path"])
                            if target == canonical(source):
                                raise ValueError("Origem e destino equivalentes")
                            if target in destinations:
                                for earlier in tasks:
                                    if any(canonical(o["path"]) == target for o in earlier["outputs"]):
                                        self.blocked_scopes.add(output_scope(earlier["processor"], earlier["job"]))
                                raise ValueError(f"Colisão de destino: {output['path']}; responsável anterior={destinations[target]}")
                            if target in owners and owners[target] != key:
                                old_key = owners[target]
                                self.check_output_transfer(old_key, processor, job, source, month, output, template)
                                output_claims.setdefault(old_key, set()).add(target)
                            elif Path(output["path"]).exists() and target not in owners:
                                prior = entry.get("legacy_fingerprints", {}).get(target)
                                if not prior:
                                    raise ValueError(f"Destino preexistente sem propriedade no histórico: {output['path']}; mova para quarentena antes da primeira execução")
                                if template:
                                    raise ValueError(f"Origem ausente; saída anterior preservada: {output['path']}")
                                if prior != fingerprint(output["path"]):
                                    raise ValueError(f"Saída anterior alterada externamente: {output['path']}")
                            elif template and Path(output["path"]).exists():
                                prior = [o for o in previous if canonical(o["path"]) == target]
                                if any(not o.get("header_sha256") for o in prior):
                                    raise ValueError(f"Origem ausente; saída real existente preservada: {output['path']}")
                                if not any(self.matches_header(o) for o in prior):
                                    raise ValueError(f"Saída de cabeçalho alterada externamente: {output['path']}")
                            destinations[target] = key
                        operation = "history_and_output_attributes"
                        reason = self.history.reason(key, attrs, sig, [o["path"] for o in outputs])
                        tasks.append({"processor": processor, "job": job, "source": source, "key": key,
                                      "sig": sig, "attrs": attrs, "outputs": outputs, "reason": reason,
                                      "template": template, "headers": headers, "obsolete_headers": obsolete_headers,
                                      "legacy_paths": legacy, "output_claims": output_claims})
                        self.event("discovery", reason or "atualizado", job, source, outputs=outputs)
                    except Exception as exc:
                        self.fail("preflight", exc, job, source, processor, key, attrs, sig, operation=operation)
                        if not self.settings["continue_on_error"]:
                            return []
        # Any collisions invalidate *both* parties; never publish either source.
        conflicting = {f["source"] for f in self.summary["failures"] if f["stage"] == "preflight" and ("Colisão" in f["error"] or "sobrepostos" in f["error"])}
        if conflicting:
            tasks = [t for t in tasks if output_scope(t["processor"], t["job"]) not in self.blocked_scopes]
        # Uma remoção no JSON não equivale ao desaparecimento de uma origem ainda configurada.
        active = {t["key"] for t in tasks} | self.confirmed_keys
        jobs_by_id = {(p, j["id"]): j for p in CONVERTERS for j in self.config[p]}
        failed_keys = {identity(p, j, Path(f["source"])) for f in self.summary["failures"] if f["source"] for p in CONVERTERS for j in self.config[p] if j["id"] == f["job_id"]}
        for key, entry in self.history.data["entries"].items():
            if key in active or key in failed_keys:
                continue
            success = entry.get("last_success", {})
            job = jobs_by_id.get((success.get("processor"), success.get("job_id")))
            historical_outputs = self.history.owned_outputs(entry)
            record = success or entry.get("last_attempt", {})
            if not historical_outputs:
                continue
            month = self.settings.get("mes_ref")
            if not entry.get("pending_publication"):
                if belongs_to_other_month(success, job, month):
                    self.exclude_from_catalog(key, record, deselected_monthly_outputs(record, job, historical_outputs))
                    continue
                if job is None or job != record.get("effective_config"):
                    self.exclude_from_catalog(key, record, historical_outputs)
                    continue
            replacements = [t["key"] for t in tasks if t["processor"] == record.get("processor")
                            and t["job"] == record.get("effective_config")]
            if (replacements and month and record["effective_config"].get("have_mes_ref")
                    and mes_ref(record.get("source_name") or record["source"], record["effective_config"]) == month
                    and (all(o.get("header_sha256") for o in historical_outputs)
                         or (not entry.get("pending_publication") and all(legacy_tab_output(o, record) for o in historical_outputs)))):
                self.superseded_outputs.append((key, replacements, record))
                continue
            for output in historical_outputs:
                path = Path(output["path"])
                if path.exists():
                    self.blocked_scopes.add((str(path.parent), path.suffix.lower()))
                    self.fail("preflight", ValueError(f"Saída histórica sem origem/job ativo: {path}. Mova para quarentena ou restaure configuração/origem"))
        return tasks

    def process(self, task):
        processor, job, source = task["processor"], task["job"], task["source"]
        key, attrs, sig, outputs = task["key"], task["attrs"], task["sig"], task["outputs"]
        reason = task["reason"]
        template = task["template"]
        input_path = template or source
        input_attrs = {k: attrs[k] for k in ("mtime_ns", "size_bytes")}
        if reason is None:
            if fingerprint(input_path) != input_attrs:
                raise ValueError("Origem mudou após planejamento")
            self.summary["skipped"] += 1
            self.confirmed_keys.add(key)
            self.summary["files"].append({"source": str(source), "status": "skipped", "reason": "atualizado",
                                         **({"header_template": str(template)} if template else {})})
            return
        stage = Path(tempfile.mkdtemp(prefix=".preingesta-stage-", dir=job["final_path"]))
        publishing = False
        prepared = []
        try:
            if fingerprint(input_path) != input_attrs:
                raise ValueError("Origem mudou antes da leitura")
            if template:
                for index, (output, payload) in enumerate(task["headers"]):
                    temp = stage / f"header-{index}"
                    temp.write_bytes(payload)
                    prepared.append(output | {"temp": str(temp)})
                if discover(job, processor, self.config):
                    raise ValueError("A origem da competência chegou durante a preparação; execute novamente")
            else:
                prepared = prepare(source, processor, job, outputs, stage, self.config, self.backend)
            if len(prepared) != len(outputs):
                raise ValueError("Conjunto preparado incompleto")
            if fingerprint(input_path) != input_attrs:
                raise ValueError("Origem alterada durante a leitura; nada publicado")
            manifest = {"run_id": self.run_id, "source": str(source), "outputs": prepared, "published": []}
            manifest_path = stage / "recovery.json"
            atomic_json(manifest_path, manifest)
            # Persist intent BEFORE publication, so even an uncatchable crash has ownership.
            intent = {"stage": str(stage), "outputs": [{k: v for k, v in o.items() if k != "temp"} for o in prepared],
                      "run_id": self.run_id, **({"header_template": str(template)} if template else {})}
            if task["legacy_paths"]:
                intent["legacy_paths"] = sorted(set(task["legacy_paths"]))
            self.history.pending(key, intent, self.attempt(processor, job, source, attrs, sig, "failed", intent["outputs"],
                                                           error="Publicação ainda não confirmada", stage="publish"),
                                 output_claims=task["output_claims"])
            publishing = True
            for output in prepared:
                os.replace(output["temp"], output["path"])
                manifest["published"].append(output["path"])
                atomic_json(manifest_path, manifest)
            final = [{k: v for k, v in o.items() if k != "temp"} | {"fingerprint": fingerprint(o["path"])} for o in prepared]
            if fingerprint(input_path) != input_attrs:
                raise ValueError("Origem alterada durante publicação; conjunto não registrado como válido. Consulte recovery.json")
            self.remove_obsolete_headers(task["obsolete_headers"])
            self.history.record(key, self.attempt(processor, job, source, attrs, sig, "success", final),
                                legacy_paths=task["legacy_paths"])
            self.confirmed_keys.add(key)
            publishing = False
            if self.history.entry(key)["last_success"] and reason == "primeiro processamento":
                self.summary["first_processed"] += 1
            else:
                self.summary["reprocessed"] += 1
            self.summary["outputs"].extend(o["path"] for o in final)
            self.summary["files"].append({"source": str(source), "status": "processed", "reason": reason, "outputs": final,
                                         **({"header_template": str(template)} if template else {})})
            self.event("publish", reason, job, source, outputs=final, status="success")
            for output in final:
                if output.get("excel_issues"):
                    labels = {"cell_errors": "erros do Excel", "missing_cache": "fórmulas sem resultado salvo"}
                    details = [
                        f"{labels[kind]} = {stats['count']} ({', '.join(stats['examples'])})"
                        for kind, stats in output["excel_issues"].items()
                    ]
                    self.warn(f"{job['id']} — campos em branco na aba {output['selector']} — " + " | ".join(details), job)
                if output.get("unmapped_bytes"):
                    self.warn(f"{input_path}: bytes sem caractere em Windows-1252 preservados como U+00XX "
                              f"(ocorrências por byte: {output['unmapped_bytes']})", job)
            # Earlier partial attempts remain inspectable until a full success.
            # Keep their recovery manifests for manual audit; discovery excludes them.
        except Exception as exc:
            if publishing:
                self.event("recovery", f"Publicação incompleta/não confirmada; manifesto preservado em {stage / 'recovery.json'}", job, source)
            generated = [{k: v for k, v in o.items() if k != "temp"} for o in prepared]
            self.fail("publish" if publishing else "convert", exc, job, source, processor, key, attrs, sig, generated or outputs)
        finally:
            if not publishing:
                shutil.rmtree(stage)

    @staticmethod
    def matches_header(output):
        path = Path(output["path"])
        expected_size = output.get("fingerprint", {}).get("size_bytes")
        if expected_size is not None and path.stat().st_size != expected_size:
            return False
        checksum = hashlib.sha256()
        with path.open("rb") as stream:
            for block in iter(lambda: stream.read(64 * 1024), b""):
                checksum.update(block)
        return checksum.hexdigest() == output["header_sha256"]

    def remove_obsolete_headers(self, outputs):
        for output in outputs:
            path = Path(output["path"])
            if path.exists():
                if not self.matches_header(output):
                    raise ValueError(f"Saída de cabeçalho alterada externamente: {path}")
                path.unlink()

    def make_metadata(self):
        owners = self.history.owners()
        self.config["_legacy_data_paths"] = {canonical(p) for entry in self.history.data["entries"].values()
                                             for p in entry.get("legacy_paths", [])} - owners.keys()
        # Uma mudança de pasta pode ter transferido o destino para a nova origem.
        self.config["_legacy_data_paths"].update(path for path, key in self.inactive_paths.items() if owners.get(path) == key)
        confirmed = {canonical(o["path"]): o["fingerprint"] for key in self.confirmed_keys
                     for o in self.history.entry(key)["last_success"]["outputs"] if o.get("fingerprint")}
        publications = {}
        for key, entry in self.history.data["entries"].items():
            success = entry.get("last_success", {})
            source_job = success.get("effective_config")
            default_controls = [self.settings["source_filename_column"]]
            if source_job and source_job.get("have_mes_ref"):
                default_controls.append(self.settings["mes_ref_column"])
            for output in success.get("outputs", []):
                path = canonical(output["path"])
                if owners.get(path) != key:
                    continue
                controls = None
                if success.get("processor") != "txt-tunnel" or output.get("header_sha256"):
                    controls = output.get("control_columns", default_controls)
                publications[path] = (source_job, output.get("selector"), controls,
                                      success.get("source_name"), output.get("txt_delimiter") == "|")
        for job in self.config["metadata-builder"]:
            target = Path(job["final_path"]) / job["output_filename"]
            try:
                partial = any(within(scope, root) or within(root, scope)
                              for scope, ext in self.blocked_scopes if ext in job["extensions"]
                              for root in job["source_paths"])
                with tempfile.TemporaryDirectory(prefix=".preingesta-metadata-", dir=job["final_path"]) as scratch:
                    temp = Path(scratch) / "metadata.csv"
                    info = metadata.build(job, self.config, temp, publications, confirmed, partial)
                    self.history.register_metadata(target)
                    os.replace(temp, target)
                for failure in info["unreadable"]:
                    self.warn(f"Metadados: {failure}", job)
                self.summary["metadata"].append({"job_id": job["id"], "path": str(target), **info})
                label = "Catálogo parcial publicado" if info["status"] == "partial" else "Publicado"
                self.event("metadata", f"{label}: {target} ({info['files']} arquivos)", job)
            except Exception as exc:
                self.fail("metadata", exc, job)
                self.summary["metadata"].append({"job_id": job["id"], "status": "failed", "path": str(target), "error": str(exc)})
                if not self.settings["continue_on_error"]:
                    break

    def execute(self):
        # Local host lock + shared destination locks. All configured scopes participate.
        paths = [Path(tempfile.gettempdir()) / ".preingesta-host.lock", Path(str(self.settings["history_path"]) + ".lock")]
        data_destinations = [j["final_path"] for section in CONVERTERS for j in self.config[section]]
        for section in CONVERTERS + ("metadata-builder",):
            for job in self.config[section]:
                paths.append(Path(job["final_path"]) / ".preingesta-run.lock")
                if section == "metadata-builder":
                    for root in metadata.catalog_roots(job):
                        if not root.is_dir() and not any(within(dest, root) for dest in data_destinations):
                            # Uma raiz somente de leitura ausente será reportada pelo catálogo.
                            continue
                        paths.append(root / ".preingesta-run.lock")
                        if job["recursive"]:
                            paths.extend(p / ".preingesta-run.lock" for p in root.rglob("*") if p.is_dir() and not p.name.startswith(".preingesta-"))
        with locks(paths, self.run_id):
            self.history = History(self.settings["history_path"])
            self.config["_previous_metadata_paths"] = self.history.data.get("metadata_outputs", [])
            log_dir = Path(self.settings["log_path"])
            log_dir.mkdir(parents=True, exist_ok=True)
            self.log_file = log_dir / f"{self.run_id}.jsonl"
            self.summary["log_file"] = str(self.log_file)
            tasks = self.preflight()
            for task in tasks:
                if self.summary["failures"] and not self.settings["continue_on_error"]:
                    break
                try:
                    self.process(task)
                except Exception as exc:
                    self.fail("read", exc, task["job"], task["source"], task["processor"], task["key"], task["attrs"], task["sig"])
            for key, replacements, record in self.superseded_outputs:
                if self.confirmed_keys.issuperset(replacements):
                    prior = self.history.owned_outputs(self.history.entry(key))
                    legacy = {o["path"] for o in prior if legacy_tab_output(o, record)}
                    try:
                        self.remove_obsolete_headers([o for o in prior if o["path"] not in legacy])
                        self.history.retire_outputs(key, legacy_paths=legacy)
                    except (OSError, ValueError) as exc:
                        for output in prior:
                            path = Path(output["path"])
                            self.blocked_scopes.add((str(path.parent), path.suffix.lower()))
                        self.fail("publish", exc)
            if self.summary["failures"] and not self.settings["continue_on_error"]:
                for job in self.config["metadata-builder"]:
                    self.summary["metadata"].append({"job_id": job["id"], "status": "not_run", "reason": "interrompido após primeiro erro"})
            else:
                self.make_metadata()
            if not self.summary["found"] and not self.summary["files"] and not self.inactive_paths:
                self.warn("Nenhuma entrada encontrada; verifique os padrões e a acessibilidade dos diretórios/compartilhamentos")
            if not self.summary["failures"] and self.summary["warnings"]:
                self.summary["status"] = "warning"
            atomic_json(log_dir / f"{self.run_id}.summary.json", self.summary)
        print(json.dumps(self.summary, ensure_ascii=False, indent=2))
        return self.summary


def run(config_path, *, mdb_backend=None):
    """Ponto de entrada. Erros globais de config/lock/histórico propagam exceção."""
    return Runner(load_config(config_path), mdb_backend=mdb_backend).execute()
