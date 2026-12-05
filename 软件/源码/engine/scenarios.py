"""P1 场景快照：锁定、比较、恢复，不覆盖原始数据集。"""
from __future__ import annotations

import hashlib
import json
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd

from engine.store import WORKSPACE, load_dataset, save_dataset

SCENARIO_DIR = WORKSPACE / "scenarios"
SCENARIO_DIR.mkdir(parents=True, exist_ok=True)


def _paths(snapshot_id: str) -> tuple[Path, Path]:
    return SCENARIO_DIR / f"{snapshot_id}.json", SCENARIO_DIR / f"{snapshot_id}.pkl"


def _read_meta(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def _write_meta(meta: dict) -> None:
    path = SCENARIO_DIR / f"{meta['id']}.json"
    path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")


def _stats(df: pd.DataFrame) -> dict:
    numeric = {}
    for col in df.select_dtypes(include="number").columns:
        s = pd.to_numeric(df[col], errors="coerce")
        numeric[str(col)] = {
            "mean": None if s.dropna().empty else round(float(s.mean()), 6),
            "sum": None if s.dropna().empty else round(float(s.sum()), 6),
            "min": None if s.dropna().empty else round(float(s.min()), 6),
            "max": None if s.dropna().empty else round(float(s.max()), 6),
        }
    return {
        "rows": int(len(df)),
        "columns": int(len(df.columns)),
        "missing": int(df.isna().sum().sum()),
        "duplicates": int(df.duplicated().sum()),
        "schema": [{"name": str(c), "dtype": str(df[c].dtype)} for c in df.columns],
        "numeric": numeric,
    }


def save_snapshot(dataset_id: str, label: str, note: str = "", locked: bool = False) -> dict:
    label = str(label or "").strip()
    if not label:
        raise ValueError("场景名称不能为空")
    df, source = load_dataset(dataset_id)
    sid = "snap_" + uuid.uuid4().hex[:10]
    fingerprint = hashlib.sha1(
        pd.util.hash_pandas_object(df, index=True).values.tobytes()
    ).hexdigest()
    meta = {
        "id": sid,
        "label": label,
        "note": str(note or ""),
        "source_dataset_id": dataset_id,
        "source_name": source.get("name", ""),
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "locked": bool(locked),
        "fingerprint": fingerprint,
        "stats": _stats(df),
    }
    df.to_pickle(_paths(sid)[1])
    _write_meta(meta)
    return meta


def list_snapshots(dataset_id: str | None = None) -> list[dict]:
    items = []
    for path in SCENARIO_DIR.glob("snap_*.json"):
        try:
            meta = _read_meta(path)
            if dataset_id and meta.get("source_dataset_id") != dataset_id:
                continue
            meta["size_bytes"] = _paths(meta["id"])[1].stat().st_size if _paths(meta["id"])[1].exists() else 0
            items.append(meta)
        except Exception:
            continue
    return sorted(items, key=lambda x: x.get("created_at", ""), reverse=True)


def get_snapshot(snapshot_id: str) -> dict:
    meta_path, data_path = _paths(snapshot_id)
    if not meta_path.exists() or not data_path.exists():
        raise FileNotFoundError("场景快照不存在")
    meta = _read_meta(meta_path)
    meta["size_bytes"] = data_path.stat().st_size
    return meta


def load_snapshot(snapshot_id: str) -> tuple[pd.DataFrame, dict]:
    meta = get_snapshot(snapshot_id)
    return pd.read_pickle(_paths(snapshot_id)[1]), meta


def preview_snapshot(snapshot_id: str, limit: int = 12) -> dict:
    df, meta = load_snapshot(snapshot_id)
    return {"meta": meta, "preview": df.head(max(1, min(limit, 50))).to_dict(orient="records")}


def compare_snapshot(snapshot_id: str, dataset_id: str) -> dict:
    old, meta = load_snapshot(snapshot_id)
    new, _ = load_dataset(dataset_id)
    old_schema = [str(c) for c in old.columns]
    new_schema = [str(c) for c in new.columns]
    old_numeric = _stats(old)["numeric"]
    new_numeric = _stats(new)["numeric"]
    metric_diff = []
    for name in sorted(set(old_numeric) & set(new_numeric)):
        before, after = old_numeric[name]["sum"], new_numeric[name]["sum"]
        delta = None if before is None or after is None else round(after - before, 6)
        pct = None if not before else round((after - before) / abs(before), 6)
        metric_diff.append({"column": name, "before": before, "after": after, "delta": delta, "pct": pct})
    return {
        "snapshot": meta,
        "before": _stats(old),
        "after": _stats(new),
        "rows_delta": len(new) - len(old),
        "added_columns": [c for c in new_schema if c not in old_schema],
        "removed_columns": [c for c in old_schema if c not in new_schema],
        "numeric_diff": metric_diff,
    }


def restore_snapshot(snapshot_id: str, name: str | None = None) -> dict:
    df, meta = load_snapshot(snapshot_id)
    return save_dataset(df, name or f"{meta.get('label', '场景')}（恢复）", {
        "source": "scenario_restore",
        "scenario_id": snapshot_id,
        "source_dataset_id": meta.get("source_dataset_id"),
    })


def set_locked(snapshot_id: str, locked: bool) -> dict:
    meta = get_snapshot(snapshot_id)
    meta["locked"] = bool(locked)
    meta.pop("size_bytes", None)
    _write_meta(meta)
    return meta


def delete_snapshot(snapshot_id: str) -> bool:
    meta = get_snapshot(snapshot_id)
    if meta.get("locked"):
        raise ValueError("场景已锁定，先解锁再删除")
    removed = False
    for path in _paths(snapshot_id):
        if path.exists():
            path.unlink()
            removed = True
    return removed
