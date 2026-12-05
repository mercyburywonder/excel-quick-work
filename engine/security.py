"""P1 本地权限、脱敏与审计。默认单机 owner，不引入账号体系。"""
from __future__ import annotations

import json
import re
import threading
from datetime import datetime
from pathlib import Path

import pandas as pd

from engine.store import WORKSPACE

SECURITY_FILE = WORKSPACE / "security.json"
AUDIT_FILE = WORKSPACE / "audit.log"
_AUDIT_LOCK = threading.Lock()

ROLES = {
    "owner": "所有者（全部权限）",
    "analyst": "分析师（可读写）",
    "viewer": "访客（只读）",
}

PII_RULES = {
    "phone": re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    "email": re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+"),
    "id_card": re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)"),
    "bank_card": re.compile(r"(?<!\d)\d{16,19}(?!\d)"),
}
HINTS = {
    "phone": ("手机", "电话", "手机号", "mobile", "phone", "tel"),
    "email": ("邮箱", "email", "e-mail", "mail"),
    "id_card": ("身份证", "证件号", "id_card", "idcard", "identity"),
    "bank_card": ("银行卡", "卡号", "bank", "card_no"),
    "name": ("姓名", "客户名", "联系人", "name", "patient", "subject_name"),
    "address": ("地址", "住址", "address", "addr"),
}
DEFAULT = {"role": "owner", "masked_columns": [], "watermark": "DataForge · 本地分析", "updated_at": ""}


def _load() -> dict:
    if not SECURITY_FILE.exists():
        return dict(DEFAULT)
    try:
        data = json.loads(SECURITY_FILE.read_text(encoding="utf-8"))
        return {**DEFAULT, **data}
    except Exception:
        return dict(DEFAULT)


def _save(data: dict) -> dict:
    data["updated_at"] = datetime.now().isoformat(timespec="seconds")
    SECURITY_FILE.parent.mkdir(parents=True, exist_ok=True)
    SECURITY_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return data


def get_security() -> dict:
    data = _load()
    data["roles"] = [{"id": k, "name": v} for k, v in ROLES.items()]
    return data


def update_security(payload: dict) -> dict:
    data = _load()
    role = str(payload.get("role") or data.get("role") or "owner")
    if role not in ROLES:
        raise ValueError("未知角色")
    data["role"] = role
    if "watermark" in payload:
        data["watermark"] = str(payload.get("watermark") or "")
    if "masked_columns" in payload:
        cols = payload.get("masked_columns") or []
        if not isinstance(cols, list):
            raise ValueError("masked_columns 必须是数组")
        data["masked_columns"] = [str(c) for c in cols]
    return _save(data)


def can_write() -> bool:
    return _load().get("role", "owner") != "viewer"


def watermark() -> str:
    return str(_load().get("watermark") or "")


def _kind_from_name(name: str) -> str | None:
    low = str(name).lower()
    for kind, hints in HINTS.items():
        if any(h.lower() in low for h in hints):
            return kind
    return None


def _mask_value(value, kind: str) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value)
    if not s:
        return s
    if kind == "phone":
        return s[:3] + "****" + s[-4:] if len(s) >= 7 else "***"
    if kind == "email":
        if "@" in s:
            local, domain = s.split("@", 1)
            return (local[:1] or "") + "***@" + domain
        return "***"
    if kind == "id_card":
        return s[:6] + "********" + s[-4:] if len(s) >= 10 else "***"
    if kind == "bank_card":
        return "**** **** **** " + s[-4:] if len(s) >= 4 else "***"
    if kind == "name":
        return s[:1] + "**" if len(s) >= 2 else "**"
    if kind == "address":
        return s[:6] + "***" if len(s) > 6 else "***"
    return "***"


def _sample_values(series: pd.Series, limit: int = 200) -> list[str]:
    vals = []
    for v in series.dropna().tolist():
        if isinstance(v, (str, int, float)):
            s = str(v).strip()
            if s and s.lower() not in {"nan", "none", "null"}:
                vals.append(s)
        if len(vals) >= limit:
            break
    return vals


def scan_pii(df: pd.DataFrame) -> dict:
    findings = []
    for col in df.columns:
        series = df[col]
        name_kind = _kind_from_name(str(col))
        is_text = pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series)
        # 电话/证件/银行卡常被 Excel 读成整数；仍按列名扫描。
        if not is_text and name_kind not in {"phone", "id_card", "bank_card"}:
            continue
        samples = _sample_values(series)
        kind, confidence, hits = name_kind, "name" if name_kind else "", 0
        if samples:
            best = (None, 0, 0)
            for k, pattern in PII_RULES.items():
                count = sum(1 for s in samples if pattern.search(s))
                if count > best[2]:
                    best = (k, count, count / max(1, len(samples)))
            if name_kind:
                if name_kind in {"name", "address"}:
                    hits = len(samples)
                else:
                    hits = sum(1 for s in samples if PII_RULES.get(name_kind, re.compile(r"$^")).search(s))
                kind = name_kind
                confidence = "high" if hits >= max(1, len(samples) * 0.5) else "medium"
            elif best[0]:
                kind = best[0]
                hits = best[1]
                confidence = "high" if best[2] >= 0.5 else "medium"
        if kind:
            masked = [_mask_value(v, kind) for v in samples[:3]]
            findings.append({
                "column": str(col),
                "kind": kind,
                "confidence": confidence,
                "hits": hits,
                "samples": masked,
            })
    return {
        "findings": findings,
        "columns": [f["column"] for f in findings],
        "count": len(findings),
        "note": "本地正则 + 列名提示识别，结果仅用于脱敏建议，未上传任何数据。",
    }


def mask_dataframe(df: pd.DataFrame, columns: list[str] | None = None,
                   kinds: dict[str, str] | None = None) -> tuple[pd.DataFrame, dict]:
    out = df.copy()
    kinds = dict(kinds or {})
    selected = list(columns or kinds.keys())
    if not selected:
        selected = scan_pii(df)["columns"]
    applied = {}
    for col in selected:
        if col not in out.columns:
            continue
        kind = kinds.get(col) or _kind_from_name(col) or "generic"
        out[col] = out[col].map(lambda v: _mask_value(v, kind))
        applied[col] = kind
    return out, applied


def log_event(action: str, path: str = "", status: int = 200, detail: str = "", actor: str | None = None) -> None:
    entry = {
        "time": datetime.now().isoformat(timespec="seconds"),
        "actor": actor or _load().get("role", "owner"),
        "action": str(action)[:160],
        "path": str(path)[:300],
        "status": int(status),
        "detail": str(detail)[:500],
    }
    line = json.dumps(entry, ensure_ascii=False)
    with _AUDIT_LOCK:
        AUDIT_FILE.parent.mkdir(parents=True, exist_ok=True)
        with AUDIT_FILE.open("a", encoding="utf-8") as fh:
            fh.write(line + "\n")


def list_audit(limit: int = 200) -> list[dict]:
    if not AUDIT_FILE.exists():
        return []
    lines = AUDIT_FILE.read_text(encoding="utf-8", errors="replace").splitlines()
    out = []
    for line in lines[-max(1, min(limit, 1000)):]:
        try:
            out.append(json.loads(line))
        except Exception:
            continue
    return list(reversed(out))


def clear_audit() -> None:
    if AUDIT_FILE.exists():
        AUDIT_FILE.unlink()
