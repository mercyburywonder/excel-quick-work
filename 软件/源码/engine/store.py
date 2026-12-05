"""本地数据集与会话状态缓存：不依赖数据库，数据不离开本机。"""
from __future__ import annotations

import json
import os
import pickle
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

ROOT = Path(os.environ.get("DATAFORGE_ROOT") or Path(__file__).resolve().parent.parent)
# 源码目录为 <项目>/软件/源码；运行数据放在 <项目>/数据/运行数据。
# 冻结版（_internal/engine）没有 软件 父目录，回退到程序目录。
PROJECT_ROOT = ROOT.parent.parent if ROOT.parent.name == "软件" else ROOT
WORKSPACE = Path(os.environ.get("DATAFORGE_WORKSPACE") or PROJECT_ROOT / "数据" / "运行数据")
DATA_DIR = WORKSPACE / "datasets"
STATE_DIR = WORKSPACE / "states"
for d in (DATA_DIR, STATE_DIR):
    d.mkdir(parents=True, exist_ok=True)

_lock = threading.RLock()


def _meta_path(dataset_id: str) -> Path:
    return DATA_DIR / f"{dataset_id}.json"


def _data_path(dataset_id: str) -> Path:
    return DATA_DIR / f"{dataset_id}.pkl"


def save_dataset(df: pd.DataFrame, name: str, meta: dict | None = None) -> dict:
    with _lock:
        dataset_id = uuid.uuid4().hex[:12]
        payload = {
            "id": dataset_id,
            "name": name,
            "rows": int(len(df)),
            "columns": [str(c) for c in df.columns],
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "meta": meta or {},
        }
        df.to_pickle(_data_path(dataset_id))
        _meta_path(dataset_id).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload


def load_dataset(dataset_id: str) -> tuple[pd.DataFrame, dict]:
    with _lock:
        if not _data_path(dataset_id).exists():
            raise FileNotFoundError("数据集不存在或已过期，请重新上传")
        df = pd.read_pickle(_data_path(dataset_id))
        meta = json.loads(_meta_path(dataset_id).read_text(encoding="utf-8"))
        return df, meta


def get_meta(dataset_id: str) -> dict:
    p = _meta_path(dataset_id)
    if not p.exists():
        raise FileNotFoundError("数据集不存在")
    return json.loads(p.read_text(encoding="utf-8"))


def list_datasets() -> list[dict]:
    out = []
    for p in sorted(DATA_DIR.glob("*.json"), key=lambda x: x.stat().st_mtime, reverse=True):
        try:
            out.append(json.loads(p.read_text(encoding="utf-8")))
        except Exception:
            continue
    return out


def delete_dataset(dataset_id: str) -> bool:
    with _lock:
        ok = False
        for p in (_data_path(dataset_id), _meta_path(dataset_id)):
            if p.exists():
                p.unlink()
                ok = True
        return ok


def save_state(state: dict, state_id: str | None = None) -> str:
    sid = state_id or uuid.uuid4().hex[:12]
    payload = {"id": sid, "updated_at": datetime.now().isoformat(timespec="seconds"), "state": state}
    (STATE_DIR / f"{sid}.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return sid


def load_state(state_id: str) -> dict:
    p = STATE_DIR / f"{state_id}.json"
    if not p.exists():
        raise FileNotFoundError("会话状态不存在")
    return json.loads(p.read_text(encoding="utf-8"))


def list_states() -> list[dict]:
    out = []
    for p in sorted(STATE_DIR.glob("*.json"), key=lambda x: x.stat().st_mtime, reverse=True)[:30]:
        try:
            out.append(json.loads(p.read_text(encoding="utf-8")))
        except Exception:
            continue
    return out
