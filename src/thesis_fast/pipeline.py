#!/usr/bin/env python3
"""Single-call orchestration for raster, DOCX, audit, package, and verify stages."""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

from common import TOOL_VERSION, atomic_write_json, canonical_json, file_stamp, resolve_path, sha256_file
from docx_batch import audit_from_report, run_manifest as run_docx
from raster import run_manifest as run_raster

_ERROR_TAIL_CHARS = 2000
_SUMMARY_CHARS = 300


def _as_text(value: str | bytes | None) -> str:
    if value is None:
        return ""
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    return value


def _run_command(command: list[str], label: str, timeout_seconds: float) -> subprocess.CompletedProcess[str]:
    try:
        completed = subprocess.run(
            command,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds,
            check=False,
        )
    except subprocess.TimeoutExpired as error:
        combined = f"{_as_text(error.stdout)}\n{_as_text(error.stderr)}".strip()
        tail = combined[-_ERROR_TAIL_CHARS:]
        raise RuntimeError(f"{label} timed out after {timeout_seconds}s: {tail}".rstrip()) from None

    if completed.returncode != 0:
        combined = f"{completed.stdout or ''}\n{completed.stderr or ''}".strip()
        tail = combined[-_ERROR_TAIL_CHARS:]
        raise RuntimeError(f"{label} failed (exit {completed.returncode}): {tail}".rstrip())
    return completed


def _last_output_line(completed: subprocess.CompletedProcess[str]) -> str:
    lines = [line.strip() for line in (completed.stdout or "").splitlines() if line.strip()]
    if not lines:
        lines = [line.strip() for line in (completed.stderr or "").splitlines() if line.strip()]
    preferred = [line for line in lines if line.startswith("PASSED")]
    return (preferred[-1] if preferred else (lines[-1] if lines else ""))[:_SUMMARY_CHARS]


def _validate_spec(spec: Any) -> tuple[dict[str, Any], dict[str, Any] | None, dict[str, Any] | None]:
    if not isinstance(spec, dict) or spec.get("version") != 1:
        raise ValueError("pipeline spec requires version=1")
    if not spec.get("docx_manifest"):
        raise ValueError("pipeline spec requires docx_manifest")

    package_spec = spec.get("package")
    if package_spec is not None:
        if not isinstance(package_spec, dict) or not package_spec.get("opc_script") or not package_spec.get("output_docx"):
            raise ValueError("package requires opc_script and output_docx")

    verify_spec = spec.get("verify")
    if verify_spec is not None:
        if not isinstance(verify_spec, dict) or not verify_spec.get("script") or not verify_spec.get("baseline"):
            raise ValueError("verify requires script and baseline")
        if package_spec is None:
            raise ValueError("verify requires package")

    return spec, package_spec, verify_spec


def _matches_hashed_file(path: Path, expected_hash: str | None, expected_stamp: Any) -> bool:
    if not expected_hash or not path.is_file():
        return False
    try:
        current_stamp = file_stamp(path)
        digest = expected_hash if current_stamp == expected_stamp else sha256_file(path)
    except OSError:
        return False
    return digest == expected_hash


def _release_cache_key(
    docx_report: dict[str, Any],
    audit_enabled: bool,
    package_spec: dict[str, Any],
    opc_script: Path,
    output_docx: Path,
    verify_spec: dict[str, Any] | None,
    script: Path | None,
    baseline: Path | None,
) -> str:
    payload = {
        "tool": TOOL_VERSION,
        "docx_cache_key": docx_report["cache_key"],
        "audit": audit_enabled,
        "package": {"opc_script": str(opc_script), "opc_sha256": sha256_file(opc_script), "output_docx": str(output_docx)},
        "verify": (
            {
                "script": str(script), "script_sha256": sha256_file(script),
                "baseline": str(baseline), "baseline_sha256": sha256_file(baseline),
                "no_repair": bool(verify_spec.get("no_repair")),
            }
            if verify_spec is not None and script is not None and baseline is not None else None
        ),
    }
    return hashlib.sha256(canonical_json(payload).encode("utf-8")).hexdigest()


def _preflight_release_paths(
    spec_path: Path,
    docx_path: Path,
    raster_path: Path | None,
    package_spec: dict[str, Any] | None,
    verify_spec: dict[str, Any] | None,
    state_path: Path,
) -> None:
    if package_spec is None:
        return
    output_docx = resolve_path(spec_path, package_spec["output_docx"])
    if output_docx.suffix.lower() != ".docx":
        raise ValueError(f"package.output_docx must end with .docx: {output_docx}")
    opc_script = resolve_path(spec_path, package_spec["opc_script"])
    protected = {spec_path.resolve(), docx_path.resolve(), opc_script.resolve()}
    docx_spec = json.loads(docx_path.read_text(encoding="utf-8"))
    input_root = resolve_path(docx_path, docx_spec["input_unpacked"]).resolve()
    output_root = resolve_path(docx_path, docx_spec["output_unpacked"]).resolve()
    if input_root in output_docx.parents or output_root in output_docx.parents or output_docx in (input_root, output_root):
        raise ValueError("package.output_docx must not be inside an unpacked input/output directory")

    for raw in docx_spec.get("operations", []):
        if raw.get("type") == "replace_media" and raw.get("source"):
            protected.add(resolve_path(docx_path, raw["source"]))
    if raster_path is not None:
        protected.add(raster_path.resolve())
        raster_spec = json.loads(raster_path.read_text(encoding="utf-8"))
        for item in raster_spec.get("items", []):
            if item.get("source"):
                protected.add(resolve_path(raster_path, item["source"]))

    if verify_spec is not None:
        baseline = resolve_path(spec_path, verify_spec["baseline"]).resolve()
        script = resolve_path(spec_path, verify_spec["script"]).resolve()
        protected.update({baseline, script})
        if baseline == output_docx.resolve():
            raise ValueError("package.output_docx must differ from verify.baseline")
    protected.add(opc_script.resolve())
    resolved_output = output_docx.resolve()
    if resolved_output in protected:
        raise ValueError(f"package.output_docx collides with protected input/script path: {resolved_output}")

    # Refuse to overwrite an arbitrary pre-existing DOCX unless explicitly authorized or managed by this pipeline.
    if resolved_output.exists():
        state = {}
        if state_path.is_file():
            try:
                state = json.loads(state_path.read_text(encoding="utf-8"))
            except (ValueError, OSError):
                state = {}
        managed = (
            state.get("managed_output_docx") == str(resolved_output)
            or str(resolved_output) in state.get("managed_outputs", [])
        )
        if not managed and not package_spec.get("allow_overwrite", False):
            raise ValueError("package.output_docx already exists and is not pipeline-managed; set allow_overwrite only after confirmation")


def _mark_managed_output(state_path: Path, output_docx: Path) -> None:
    state = {}
    if state_path.is_file():
        try:
            loaded = json.loads(state_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                state = loaded
        except (ValueError, OSError):
            state = {}
    managed = set(state.get("managed_outputs", []))
    managed.add(str(output_docx.resolve()))
    state["managed_outputs"] = sorted(managed)
    state["managed_output_docx"] = str(output_docx.resolve())
    atomic_write_json(state_path, state, sync=False)


def run_pipeline(spec_file: str | Path) -> dict[str, Any]:
    """Run configured stages and return only compact summaries; never print output."""
    started = time.perf_counter()
    spec_path = Path(spec_file).resolve()
    spec, package_spec, verify_spec = _validate_spec(json.loads(spec_path.read_text(encoding="utf-8")))
    timeout_seconds = float(spec.get("timeout_seconds", 600))
    docx_path = resolve_path(spec_path, spec["docx_manifest"])
    state_path = spec_path.with_name(f".{spec_path.name}.thesis-fast-pipeline-cache.json")
    raster_path = resolve_path(spec_path, spec["raster_manifest"]) if spec.get("raster_manifest") else None
    _preflight_release_paths(spec_path, docx_path, raster_path, package_spec, verify_spec, state_path)

    stages: list[dict[str, Any]] = []
    result: dict[str, Any] = {
        "status": "PASS",
        "tool_version": TOOL_VERSION,
        "stages": stages,
    }

    if spec.get("raster_manifest"):
        raster_path = resolve_path(spec_path, spec["raster_manifest"])
        raster_report = run_raster(
            raster_path,
            jobs=int(spec.get("raster_jobs", 0)),
            use_cache=not bool(spec.get("no_cache", False)),
        )
        if raster_report.get("status") != "PASS":
            raise RuntimeError(f"raster did not pass: {raster_report.get('status')}")
        raster_summary = {
            "items": raster_report["items"],
            "rendered": raster_report["rendered"],
            "cached": raster_report["cached"],
        }
        result["raster"] = raster_summary
        stages.append({"name": "raster", "status": "PASS", **raster_summary, "elapsed_ms": raster_report.get("elapsed_ms", 0)})

    docx_report = run_docx(docx_path, use_cache=not bool(spec.get("no_cache", False)))
    output_unpacked = Path(docx_report["output_unpacked"])
    transaction_report = output_unpacked.with_name(f".{output_unpacked.name}.thesis-fast-report.json").resolve()
    docx_summary = {
        "output_unpacked": str(docx_report["output_unpacked"]),
        "changed_parts": list(docx_report["changed_parts"]),
        "text_change_count": docx_report["text_change_count"],
    }
    result["docx"] = docx_summary
    result["transaction_report"] = str(transaction_report)
    stages.append({
        "name": "docx", "status": docx_report.get("status", "PASS"),
        "changed_parts": len(docx_report["changed_parts"]),
        "text_change_count": docx_report["text_change_count"],
        "elapsed_ms": docx_report.get("elapsed_ms", 0),
    })

    if spec.get("audit", True):
        audit_report = audit_from_report(transaction_report)
        if audit_report.get("status") != "PASS":
            raise RuntimeError(f"audit did not pass: {audit_report.get('status')}")
        audit_summary = {
            "changed_parts": audit_report["changed_parts"],
            "text_changes": audit_report["text_changes"],
            "media": audit_report["media"],
        }
        result["audit"] = audit_summary
        stages.append({"name": "audit", "status": "PASS", **audit_summary, "elapsed_ms": audit_report.get("elapsed_ms", 0)})

    output_docx: Path | None = None
    script: Path | None = None
    baseline: Path | None = None
    opc_script: Path | None = None
    cache_key: str | None = None
    release_cache_enabled = bool(spec.get("release_cache", True)) and not bool(spec.get("no_cache", False))
    previous_state: dict[str, Any] = {}
    if package_spec is not None:
        opc_script = resolve_path(spec_path, package_spec["opc_script"])
        output_docx = resolve_path(spec_path, package_spec["output_docx"])
        if verify_spec is not None:
            script = resolve_path(spec_path, verify_spec["script"])
            baseline = resolve_path(spec_path, verify_spec["baseline"])
        cache_key = _release_cache_key(
            docx_report, bool(spec.get("audit", True)), package_spec, opc_script, output_docx,
            verify_spec, script, baseline,
        )
        if release_cache_enabled and state_path.is_file():
            try:
                loaded = json.loads(state_path.read_text(encoding="utf-8"))
                if isinstance(loaded, dict):
                    previous_state = loaded
            except (ValueError, OSError):
                previous_state = {}

    release_cache_hit = bool(
        release_cache_enabled and cache_key and output_docx is not None
        and previous_state.get("cache_key") == cache_key
        and (verify_spec is None or isinstance(previous_state.get("verify_summary"), str))
        and _matches_hashed_file(
            output_docx, previous_state.get("output_docx_sha256"),
            previous_state.get("output_docx_stamp"),
        )
    )

    if release_cache_hit and output_docx is not None:
        result["package"] = {"output_docx": str(output_docx)}
        stages.append({"name": "package", "status": "CACHED", "elapsed_ms": 0.0})
        if verify_spec is not None:
            summary = previous_state["verify_summary"]
            result["verify"] = {"status": "PASS", "summary": summary}
            stages.append({"name": "verify", "status": "CACHED", "summary": summary, "elapsed_ms": 0.0})
        result["release_cache"] = "hit"
    else:
        if package_spec is not None:
            assert opc_script is not None and output_docx is not None
            _mark_managed_output(state_path, output_docx)
            stage_started = time.perf_counter()
            _run_command(
                [sys.executable, str(opc_script), "pack", str(output_unpacked), str(output_docx)],
                "package",
                timeout_seconds,
            )
            result["package"] = {"output_docx": str(output_docx)}
            stages.append({
                "name": "package", "status": "PASS",
                "elapsed_ms": round((time.perf_counter() - stage_started) * 1000, 3),
            })

        summary = ""
        if verify_spec is not None:
            assert output_docx is not None and script is not None and baseline is not None
            command = [sys.executable, str(script), str(output_docx), "--baseline", str(baseline)]
            if verify_spec.get("no_repair"):
                command.append("--no-repair")
            stage_started = time.perf_counter()
            completed = _run_command(command, "verify", timeout_seconds)
            summary = _last_output_line(completed)
            result["verify"] = {"status": "PASS", "summary": summary}
            stages.append({
                "name": "verify", "status": "PASS", "summary": summary,
                "elapsed_ms": round((time.perf_counter() - stage_started) * 1000, 3),
            })

        if release_cache_enabled and cache_key and output_docx is not None and output_docx.is_file():
            output_digest = sha256_file(output_docx)
            managed_state = {}
            if state_path.is_file():
                try:
                    loaded = json.loads(state_path.read_text(encoding="utf-8"))
                    if isinstance(loaded, dict):
                        managed_state = loaded
                except (ValueError, OSError):
                    managed_state = {}
            managed_state.update({
                "cache_key": cache_key,
                "managed_output_docx": str(output_docx.resolve()),
                "output_docx_sha256": output_digest,
                "output_docx_stamp": file_stamp(output_docx),
                "verify_summary": summary if verify_spec is not None else None,
            })
            atomic_write_json(state_path, managed_state, sync=False)
        result["release_cache"] = "miss"

    result["elapsed_ms"] = round((time.perf_counter() - started) * 1000, 3)
    return result
