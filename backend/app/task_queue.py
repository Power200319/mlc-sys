"""Small disk-backed FIFO for memory-heavy gradebook/report tasks.

The web process only stores uploads and enqueues a task. A separate process
handles one task at a time so concurrent users do not multiply LibreOffice
and workbook memory use.
"""
from __future__ import annotations

import json
import logging
import os
import shutil
import time
import uuid
from pathlib import Path
from typing import Any

from django.conf import settings


MAX_QUEUED_TASKS = 25
TASK_RETENTION_SECONDS = 6 * 60 * 60
logger = logging.getLogger(__name__)


def _root() -> Path:
    root = Path(settings.MLCIS_TASK_DIR)
    for name in ("pending", "active", "inputs", "states"):
        (root / name).mkdir(parents=True, exist_ok=True)
    return root


def _write_json(path: Path, value: dict[str, Any]) -> None:
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
    os.replace(temporary, path)


def _state_path(task_id: str) -> Path:
    return _root() / "states" / f"{task_id}.json"


def _purge_old_states() -> None:
    cutoff = time.time() - TASK_RETENTION_SECONDS
    root = _root()
    for path in (root / "states").glob("*.json"):
        try:
            if path.stat().st_mtime < cutoff:
                path.unlink(missing_ok=True)
        except OSError:
            continue


def enqueue(operation: str, params: dict[str, Any], files: dict[str, Any]) -> str:
    """Save uploaded files and atomically add a bounded FIFO task."""
    if operation not in {"process", "generate_direct", "generate_review"}:
        raise ValueError("Unsupported queued operation.")
    root = _root()
    _purge_old_states()
    pending = sorted((root / "pending").glob("*.json"))
    active = list((root / "active").glob("*.json"))
    if len(pending) + len(active) >= MAX_QUEUED_TASKS:
        raise OverflowError("The report queue is full. Please try again in a few minutes.")

    task_id = uuid.uuid4().hex
    input_dir = root / "inputs" / task_id
    input_dir.mkdir(parents=True, exist_ok=False)
    saved_files: dict[str, dict[str, str]] = {}
    try:
        for field, value in files.items():
            if value is None:
                continue
            is_list = isinstance(value, (list, tuple))
            uploads = value if is_list else [value]
            descriptors = []
            for upload in uploads:
                file_path = input_dir / f"{len(saved_files):02d}-{len(descriptors):02d}.upload"
                with file_path.open("wb") as destination:
                    for chunk in upload.chunks():
                        destination.write(chunk)
                descriptors.append({"path": str(file_path), "name": Path(upload.name).name})
            saved_files[field] = descriptors if is_list else descriptors[0]
        task = {
            "task_id": task_id,
            "operation": operation,
            "params": params,
            "files": saved_files,
            "created_at": time.time(),
        }
        _write_json(_state_path(task_id), {
            "task_id": task_id,
            "status": "queued",
            "created_at": task["created_at"],
            "operation": operation,
            "branch": params.get("branch", ""),
        })
        _write_json(root / "pending" / f"{task['created_at']:.6f}-{task_id}.json", task)
    except Exception:
        shutil.rmtree(input_dir, ignore_errors=True)
        _state_path(task_id).unlink(missing_ok=True)
        raise
    return task_id


def task_status(task_id: str) -> dict[str, Any] | None:
    if not task_id.isalnum() or len(task_id) != 32:
        return None
    path = _state_path(task_id)
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if state.get("status") == "queued":
        root = _root()
        queue_files = sorted((root / "pending").glob("*.json"))
        active_files = sorted((root / "active").glob("*.json"))
        own_position = next(
            (index for index, item in enumerate(queue_files, 1) if item.name.endswith(f"-{task_id}.json")),
            1,
        )
        state["queue_position"] = own_position + len(active_files)
        if active_files:
            try:
                active = json.loads(active_files[0].read_text(encoding="utf-8"))
                state["active_branch"] = active.get("params", {}).get("branch", "")
                state["active_operation"] = active.get("operation", "")
            except (OSError, ValueError):
                pass
    return state


def next_task() -> tuple[Path, dict[str, Any]] | None:
    root = _root()
    for pending_path in sorted((root / "pending").glob("*.json")):
        active_path = root / "active" / f"{pending_path.stem}.json"
        try:
            os.replace(pending_path, active_path)
        except FileNotFoundError:
            continue
        try:
            return active_path, json.loads(active_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            active_path.unlink(missing_ok=True)
    return None


def recover_interrupted_tasks() -> None:
    """Return claims left by a worker restart to the head of the FIFO."""
    root = _root()
    for active_path in sorted((root / "active").glob("*.json")):
        try:
            task = json.loads(active_path.read_text(encoding="utf-8"))
            task_id = task["task_id"]
            task["created_at"] = min(float(task.get("created_at", time.time())), time.time() - 1)
            pending_path = root / "pending" / f"{task['created_at']:.6f}-{task_id}.json"
            _write_json(pending_path, task)
            set_task_state(task_id, "queued", recovered=True)
            active_path.unlink(missing_ok=True)
        except (OSError, ValueError, KeyError):
            logger.exception("Could not recover interrupted task file %s", active_path)


def set_task_state(task_id: str, status: str, **values: Any) -> None:
    state = {"task_id": task_id, "status": status, "updated_at": time.time(), **values}
    _write_json(_state_path(task_id), state)


def finish_task(task_path: Path, task: dict[str, Any]) -> None:
    task_path.unlink(missing_ok=True)
    shutil.rmtree(_root() / "inputs" / task["task_id"], ignore_errors=True)
