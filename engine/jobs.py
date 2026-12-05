"""P0 批处理 / 定时任务：连接 → 映射 → 保存数据集 → 质量检查 → 运行日志。"""
from __future__ import annotations

import json
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from engine.connectors import get_connection, run_connection
from engine.mapping import apply_mapping, get_mapping_profile
from engine.quality import get_quality_profile, run_quality
from engine.store import WORKSPACE, save_dataset

JOBS_FILE = WORKSPACE / "jobs.json"
RUNS_FILE = WORKSPACE / "job_runs.json"
MIN_INTERVAL = 60
MAX_RUNS = 500

_lock = threading.RLock()


def _now() -> datetime:
    return datetime.now()


def _iso(dt: datetime | None = None) -> str:
    return (dt or _now()).isoformat(timespec="seconds")


def _read_jobs() -> list[dict]:
    if not JOBS_FILE.exists():
        return []
    try:
        data = json.loads(JOBS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write_jobs(items: list[dict]) -> None:
    JOBS_FILE.parent.mkdir(parents=True, exist_ok=True)
    JOBS_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


def _read_runs() -> list[dict]:
    if not RUNS_FILE.exists():
        return []
    try:
        data = json.loads(RUNS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write_runs(items: list[dict]) -> None:
    RUNS_FILE.parent.mkdir(parents=True, exist_ok=True)
    RUNS_FILE.write_text(json.dumps(items[-MAX_RUNS:], ensure_ascii=False, indent=2), encoding="utf-8")


def list_jobs() -> list[dict]:
    with _lock:
        return _read_jobs()


def get_job(job_id: str) -> dict:
    for item in _read_jobs():
        if item.get("id") == job_id:
            return item
    raise ValueError("任务不存在")


def save_job(payload: dict) -> dict:
    name = str(payload.get("name", "")).strip()
    if not name:
        raise ValueError("请填写任务名称")
    connection_id = str(payload.get("connection_id", "")).strip()
    if not connection_id:
        raise ValueError("请选择数据连接")
    get_connection(connection_id)
    interval = max(MIN_INTERVAL, int(payload.get("interval_seconds") or 3600))
    mapping_id = str(payload.get("mapping_id", "")).strip()
    quality_id = str(payload.get("quality_id", "")).strip()
    if mapping_id:
        get_mapping_profile(mapping_id)
    if quality_id:
        get_quality_profile(quality_id)
    with _lock:
        items = _read_jobs()
        existing = next((x for x in items if x.get("id") == payload.get("id")), None)
        item = existing or {
            "id": uuid.uuid4().hex[:12],
            "created_at": _iso(),
            "next_run": _iso(_now() + timedelta(seconds=interval)),
        }
        item.update({
            "name": name,
            "connection_id": connection_id,
            "mapping_id": mapping_id,
            "quality_id": quality_id,
            "dataset_name": str(payload.get("dataset_name") or name),
            "interval_seconds": interval,
            "enabled": bool(payload.get("enabled", True)),
            "updated_at": _iso(),
        })
        if not item.get("next_run"):
            item["next_run"] = _iso(_now() + timedelta(seconds=interval))
        if existing is None:
            items.append(item)
        else:
            items = [item if x.get("id") == item["id"] else x for x in items]
        _write_jobs(items)
        return item


def delete_job(job_id: str) -> bool:
    with _lock:
        items = _read_jobs()
        remain = [x for x in items if x.get("id") != job_id]
        if len(remain) == len(items):
            return False
        _write_jobs(remain)
        return True


def toggle_job(job_id: str, enabled: bool | None = None) -> dict:
    with _lock:
        items = _read_jobs()
        for item in items:
            if item.get("id") == job_id:
                item["enabled"] = (not item.get("enabled", True)) if enabled is None else bool(enabled)
                item["updated_at"] = _iso()
                item["next_run"] = _iso(_now() + timedelta(seconds=int(item.get("interval_seconds") or 3600)))
                _write_jobs(items)
                return item
    raise ValueError("任务不存在")


def list_runs(job_id: str | None = None, limit: int = 50) -> list[dict]:
    runs = _read_runs()
    if job_id:
        runs = [x for x in runs if x.get("job_id") == job_id]
    return list(reversed(runs[-max(1, limit):]))


def execute_job(job_or_id: dict | str) -> dict:
    """执行一次任务并写入日志；失败不抛出，返回 failed 运行记录。"""
    job = get_job(job_or_id) if isinstance(job_or_id, str) else job_or_id
    started = _now()
    run = {
        "id": uuid.uuid4().hex[:12],
        "job_id": job.get("id"),
        "job_name": job.get("name"),
        "started_at": _iso(started),
        "finished_at": "",
        "status": "running",
        "rows": 0,
        "columns": 0,
        "dataset_id": "",
        "quality_score": None,
        "quality_failed": 0,
        "blocked": False,
        "error": "",
    }
    try:
        raw = run_connection(job["connection_id"])
        mapped = raw
        mapping_log = None
        if job.get("mapping_id"):
            profile = get_mapping_profile(job["mapping_id"])
            mapped, mapping_log = apply_mapping(raw, profile.get("rules") or [], keep_unmapped=True)
        dataset = save_dataset(mapped, job.get("dataset_name") or job.get("name") or "定时任务", {
            "source": "job",
            "job_id": job.get("id"),
            "job_name": job.get("name"),
            "connection_id": job.get("connection_id"),
            "mapping_id": job.get("mapping_id"),
            "mapping_log": mapping_log,
            "run_id": run["id"],
        })
        run.update({
            "rows": int(len(mapped)),
            "columns": int(mapped.shape[1]),
            "dataset_id": dataset["id"],
            "status": "success",
        })
        if job.get("quality_id"):
            qp = get_quality_profile(job["quality_id"])
            q = run_quality(mapped, qp.get("rules") or [])
            run["quality_score"] = q["score"]
            run["quality_failed"] = q["failed"]
            run["quality_grade"] = q["grade"]
            run["quality"] = {"score": q["score"], "grade": q["grade"], "failed": q["failed"], "issues": q["issues"][:20]}
            if any(x.get("severity") == "high" for x in q["issues"]):
                run["status"] = "blocked"
                run["blocked"] = True
    except Exception as exc:
        run["status"] = "failed"
        run["error"] = str(exc)
    run["finished_at"] = _iso()
    with _lock:
        runs = _read_runs()
        runs.append(run)
        _write_runs(runs)
        items = _read_jobs()
        for item in items:
            if item.get("id") == job.get("id"):
                item["last_run"] = run["started_at"]
                item["last_status"] = run["status"]
                item["last_error"] = run["error"]
                item["last_dataset_id"] = run.get("dataset_id", "")
                interval = int(item.get("interval_seconds") or 3600)
                item["next_run"] = _iso(_now() + timedelta(seconds=interval))
                break
        _write_jobs(items)
    return run


class JobScheduler:
    """轻量后台调度器：按间隔轮询，最多两个任务并行。"""

    def __init__(self):
        self._thread: threading.Thread | None = None
        self._stop = threading.Event()
        self._inflight: set[str] = set()
        self._executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix="dataforge-job")
        self._lock = threading.RLock()

    def start(self) -> None:
        with self._lock:
            if self._thread and self._thread.is_alive():
                return
            self._thread = threading.Thread(target=self._loop, name="dataforge-scheduler", daemon=True)
            self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        self._executor.shutdown(wait=False, cancel_futures=True)

    def _loop(self) -> None:
        while not self._stop.wait(5):
            try:
                self.tick()
            except Exception:
                # 调度器自身不因单次异常退出
                pass

    def tick(self) -> None:
        now = _now()
        for job in _read_jobs():
            if not job.get("enabled", True):
                continue
            try:
                due = datetime.fromisoformat(str(job.get("next_run") or "")) <= now
            except Exception:
                due = True
            if not due:
                continue
            with self._lock:
                if job["id"] in self._inflight:
                    continue
                self._inflight.add(job["id"])
            try:
                self._executor.submit(self._run_one, job)
            except Exception:
                with self._lock:
                    self._inflight.discard(job["id"])

    def _run_one(self, job: dict) -> None:
        try:
            execute_job(job)
        finally:
            with self._lock:
                self._inflight.discard(job.get("id"))


scheduler = JobScheduler()
