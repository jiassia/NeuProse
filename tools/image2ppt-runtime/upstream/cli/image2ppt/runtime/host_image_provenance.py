"""Neuprose host image provenance checks for page and deck validation.

The host is the trust boundary for provider/model identity. These checks bind the
host-supplied digest to page-local artifacts; they do not authenticate a provider.
"""

import hashlib
import json
import re
from pathlib import Path

from deck_run_state import resolve_inside

HOST_BACKEND = "neuprose-image"
IDENTIFIER = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._/@:+-]{0,255}$")
HASH = re.compile(r"^[a-f0-9]{64}$")


def sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def metadata_errors(provider, model, source_sha256):
    errors = []
    for label, value in (("provider", provider), ("model", model)):
        if not isinstance(value, str) or not IDENTIFIER.fullmatch(value) or "://" in value or value.lower().startswith(("sk-", "bearer-")):
            errors.append(f"{label} must be a non-empty provider/model identifier")
    if not isinstance(source_sha256, str) or not HASH.fullmatch(source_sha256):
        errors.append("source_sha256 must be a lowercase SHA-256 digest")
    return errors


def _inside(page_dir, value):
    if not isinstance(value, str) or not value.strip():
        raise ValueError("path is missing")
    return resolve_inside(page_dir, value)


def check_host_jobs(page_dir, manifest=None, expected_contract=None):
    """Return violations for host jobs, leaving other upstream backends unchanged."""
    page_dir = Path(page_dir).resolve()
    errors = []

    def bad(field, reason):
        errors.append({"field": field, "reason": reason})

    try:
        request = json.loads((page_dir / "page_request.json").read_text(encoding="utf-8"))
        contract = request.get("image_backend") or {}
        if not isinstance(contract, dict):
            raise ValueError("image_backend must be an object")
    except (OSError, ValueError, TypeError, AttributeError):
        try:
            recorded = json.loads((page_dir / "imagegen-jobs.json").read_text(encoding="utf-8"))
            has_host_jobs = any(isinstance(job, dict) and job.get("backend") == HOST_BACKEND for job in recorded.get("jobs", []))
        except (OSError, ValueError, TypeError, AttributeError):
            has_host_jobs = False
        if has_host_jobs or (expected_contract and expected_contract.get("backend_id") == HOST_BACKEND):
            bad("page_request.json", "missing or invalid host image contract")
        return errors

    if expected_contract is not None and (
        expected_contract.get("backend_id") == HOST_BACKEND or contract.get("backend_id") == HOST_BACKEND
    ) and contract != expected_contract:
        bad("page_request.json.image_backend", "does not match the run image backend contract")
    if contract.get("backend_id") != HOST_BACKEND:
        try:
            recorded = json.loads((page_dir / "imagegen-jobs.json").read_text(encoding="utf-8"))
            if any(isinstance(job, dict) and job.get("backend") == HOST_BACKEND for job in recorded.get("jobs", [])):
                bad("page_request.json.image_backend", "host image jobs require the host page contract")
        except (OSError, ValueError, TypeError, AttributeError):
            pass
        return errors

    if (contract.get("tool_name") != "image_generate"
            or contract.get("tool_call") != "Neuprose host image_generate"
            or contract.get("fallback_command") is not None
            or contract.get("requires_openai_api_key") is not False
            or contract.get("model") is not None):
        bad("page_request.json.image_backend", "fixed host image contract was changed")

    try:
        payload = json.loads((page_dir / "imagegen-jobs.json").read_text(encoding="utf-8"))
        jobs = payload["jobs"]
        if not isinstance(jobs, list):
            raise ValueError("jobs must be a list")
    except (OSError, ValueError, TypeError, KeyError):
        bad("imagegen-jobs.json", "missing or invalid host image jobs")
        return errors

    outputs = {}
    split_assets = {}
    ids = set()
    for index, job in enumerate(jobs):
        field = f"imagegen-jobs.json.jobs[{index}]"
        if not isinstance(job, dict):
            bad(field, "job must be an object")
            continue
        job_id = job.get("job_id")
        if not isinstance(job_id, str) or not job_id.strip() or job_id in ids:
            bad(field + ".job_id", "job id must be non-empty and unique")
        else:
            ids.add(job_id)
        if job.get("backend") != HOST_BACKEND:
            bad(field + ".backend", "host contract requires neuprose-image")
        if job.get("status") not in {"recorded", "processed"}:
            bad(field + ".status", "host image must be recorded or processed")
        if job.get("fallback_reason") is not None:
            bad(field + ".fallback_reason", "host contract does not permit a CLI fallback")
        for error in metadata_errors(job.get("provider"), job.get("model"), job.get("source_sha256")):
            bad(field, error)
        try:
            output = _inside(page_dir, job.get("output"))
            if not output.is_file():
                raise ValueError("recorded output is missing")
            actual = sha256(output)
            if actual != job.get("source_sha256") or actual != job.get("output_sha256"):
                bad(field + ".output_sha256", "selected image and page-local output hashes do not match")
            source = page_dir / "source.png"
            if not source.is_file() or sha256(source) != job.get("page_source_sha256"):
                bad(field + ".page_source_sha256", "source page is missing or changed")
            elif actual == sha256(source):
                bad(field + ".output", "generated output is identical to the source page")
            if output in outputs:
                bad(field + ".output", "multiple jobs cannot claim the same output")
            outputs[output] = job
        except (ValueError, OSError):
            bad(field + ".output", "recorded output is missing or outside the page")
            continue

        derived = job.get("derived_assets", [])
        if not isinstance(derived, list):
            bad(field + ".derived_assets", "derived_assets must be a list")
            continue
        if derived:
            try:
                alpha = _inside(page_dir, job.get("alpha"))
                alpha_hash = job.get("alpha_sha256")
                if not alpha.is_file() or not isinstance(alpha_hash, str) or not HASH.fullmatch(alpha_hash) or sha256(alpha) != alpha_hash:
                    raise ValueError("alpha sheet hash mismatch")
            except (ValueError, OSError):
                bad(field + ".alpha_sha256", "processed alpha sheet is missing or changed")
        for item in derived:
            try:
                if not isinstance(item, dict):
                    raise ValueError("invalid item")
                asset = _inside(page_dir, item.get("path"))
                if not asset.is_file() or not HASH.fullmatch(str(item.get("sha256") or "")) or sha256(asset) != item.get("sha256"):
                    raise ValueError("asset hash mismatch")
                if asset in split_assets:
                    raise ValueError("duplicate asset")
                split_assets[asset] = job
            except (ValueError, OSError):
                bad(field + ".derived_assets", "split asset is missing, outside the page, duplicated, or changed")

    if manifest is not None:
        for index, item in enumerate(manifest.get("asset_provenance", [])):
            if not isinstance(item, dict) or item.get("source_type") not in {"imagegen", "asset-sheet-separated"}:
                continue
            field = f"asset_provenance[{index}]"
            try:
                asset = _inside(page_dir, item.get("path"))
                if item.get("source_type") == "imagegen":
                    if asset not in outputs:
                        bad(field, "generated image has no matching trusted host import")
                else:
                    job = split_assets.get(asset)
                    source = _inside(page_dir, item.get("source"))
                    allowed = {_inside(page_dir, job.get("output"))} if job else set()
                    if job and job.get("alpha"):
                        allowed.add(_inside(page_dir, job["alpha"]))
                    if not job or job.get("status") != "processed" or source not in allowed:
                        bad(field, "separated asset has no matching processed host sheet")
            except (ValueError, OSError):
                bad(field, "generated asset provenance path is invalid")
    return errors
