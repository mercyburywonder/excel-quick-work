"""P0 数据质量规则引擎：非空、唯一、枚举、范围、正则、长度、组合重复。"""
from __future__ import annotations

import json
import math
import re
import threading
import uuid
from datetime import datetime
from typing import Any

import pandas as pd

from engine.store import WORKSPACE

QUALITY_FILE = WORKSPACE / "quality_profiles.json"
SEVERITIES = {
    "high": {"label": "阻断", "weight": 3},
    "medium": {"label": "警告", "weight": 2},
    "low": {"label": "提示", "weight": 1},
}
RULE_TYPES = [
    {"id": "not_null", "label": "非空", "params": []},
    {"id": "unique", "label": "唯一", "params": []},
    {"id": "in_set", "label": "枚举值", "params": [{"key": "values", "label": "允许值（逗号分隔）", "type": "list"}]},
    {"id": "range", "label": "数值范围", "params": [
        {"key": "min", "label": "最小值", "type": "number"},
        {"key": "max", "label": "最大值", "type": "number"},
    ]},
    {"id": "regex", "label": "正则格式", "params": [{"key": "pattern", "label": "正则表达式", "type": "text"}]},
    {"id": "max_length", "label": "最大长度", "params": [{"key": "max", "label": "最大字符数", "type": "number"}]},
    {"id": "duplicate", "label": "组合重复", "params": [{"key": "columns", "label": "组合列（逗号分隔）", "type": "list"}]},
]

# 行业质量规则包：仅使用标准字段名，套用前会跳过不存在的列。
QUALITY_TEMPLATES = [
    {
        "id": "sales", "name": "销售明细质量包", "industry": "商业 / 零售",
        "rules": [
            {"column": "order_id", "type": "not_null", "severity": "high", "params": {}},
            {"column": "order_id", "type": "unique", "severity": "high", "params": {}},
            {"column": "order_date", "type": "not_null", "severity": "high", "params": {}},
            {"column": "qty", "type": "range", "severity": "medium", "params": {"min": 0}},
            {"column": "revenue", "type": "range", "severity": "medium", "params": {"min": 0}},
            {"column": "discount", "type": "range", "severity": "low", "params": {"min": 0, "max": 1}},
        ],
    },
    {
        "id": "medical", "name": "临床数据质量包", "industry": "医药 / 临床",
        "rules": [
            {"column": "subject_id", "type": "not_null", "severity": "high", "params": {}},
            {"column": "subject_id", "type": "unique", "severity": "high", "params": {}},
            {"column": "treatment", "type": "not_null", "severity": "high", "params": {}},
            {"column": "age", "type": "range", "severity": "medium", "params": {"min": 0, "max": 120}},
        ],
    },
    {
        "id": "internet", "name": "互联网漏斗质量包", "industry": "互联网 / 增长",
        "rules": [
            {"column": "date", "type": "not_null", "severity": "high", "params": {}},
            {"column": "channel", "type": "not_null", "severity": "high", "params": {}},
            {"column": "impressions", "type": "range", "severity": "medium", "params": {"min": 0}},
            {"column": "clicks", "type": "range", "severity": "medium", "params": {"min": 0}},
            {"column": "retention", "type": "range", "severity": "medium", "params": {"min": 0, "max": 1}},
        ],
    },
    {
        "id": "finance", "name": "财务总账质量包", "industry": "财务 / 集团",
        "rules": [
            {"column": "entity", "type": "not_null", "severity": "high", "params": {}},
            {"column": "account", "type": "not_null", "severity": "high", "params": {}},
            {"column": "amount", "type": "not_null", "severity": "high", "params": {}},
            {"column": "period", "type": "regex", "severity": "low", "params": {"pattern": r"^\d{4}[-/]?\d{1,2}$"}},
        ],
    },
]

_lock = threading.RLock()


def catalog() -> dict:
    return {"types": RULE_TYPES, "severities": [{"id": k, **v} for k, v in SEVERITIES.items()], "templates": QUALITY_TEMPLATES}


def _json_cell(value: Any) -> Any:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.isoformat(sep=" ")
    if hasattr(value, "item"):
        try:
            value = value.item()
        except Exception:
            pass
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _sample_rows(df: pd.DataFrame, mask: pd.Series, columns: list[str], limit: int = 5) -> list[dict]:
    if not isinstance(mask, pd.Series) or not mask.any():
        return []
    positions = list(df.index[mask.fillna(False)])[:limit]
    rows = []
    for pos in positions:
        try:
            row = df.loc[pos]
        except Exception:
            continue
        values = {col: _json_cell(row[col]) for col in columns if col in df.columns}
        # 行号按 Excel 习惯：表头占第 1 行，因此 +2。
        try:
            row_no = int(df.index.get_loc(pos)) + 2
        except Exception:
            row_no = len(rows) + 2
        rows.append({"row": row_no, "values": values})
    return rows


def _columns_from_params(params: dict, fallback: str) -> list[str]:
    raw = params.get("columns") or fallback
    if isinstance(raw, str):
        raw = [x.strip() for x in re.split(r"[,，]", raw) if x.strip()]
    return [str(x) for x in (raw or []) if str(x).strip()]


def _evaluate(df: pd.DataFrame, rule: dict) -> dict:
    rtype = str(rule.get("type", ""))
    column = str(rule.get("column", "")).strip()
    params = rule.get("params") or {}
    severity = rule.get("severity") if rule.get("severity") in SEVERITIES else "medium"
    base = {
        "id": rule.get("id") or uuid.uuid4().hex[:8],
        "column": column,
        "type": rtype,
        "label": next((x["label"] for x in RULE_TYPES if x["id"] == rtype), rtype),
        "severity": severity,
        "message": str(rule.get("message", "")),
        "passed": True,
        "failed_count": 0,
        "total": int(len(df)),
        "samples": [],
    }
    if not column and rtype != "duplicate":
        return {**base, "passed": False, "failed_count": len(df), "error": "未选择字段"}
    if column and column not in df.columns and rtype != "duplicate":
        return {**base, "passed": False, "failed_count": len(df), "error": f"字段不存在：{column}"}

    try:
        if rtype == "not_null":
            mask = df[column].isna()
            detail = "空值"
        elif rtype == "unique":
            mask = df[column].duplicated(keep=False)
            detail = "重复值"
        elif rtype == "in_set":
            values = params.get("values")
            if isinstance(values, str):
                values = [x.strip() for x in re.split(r"[,，]", values) if x.strip()]
            values = {str(x) for x in (values or [])}
            mask = ~df[column].astype("string").isin(values)
            detail = f"不在允许值（{', '.join(sorted(values))}）"
        elif rtype == "range":
            values = pd.to_numeric(
                df[column].astype("string").str.replace(r"[,，¥￥元%\s]", "", regex=True),
                errors="coerce",
            )
            mask = values.isna()
            lo, hi = params.get("min"), params.get("max")
            if lo not in (None, ""):
                mask = mask | (values < float(lo))
            if hi not in (None, ""):
                mask = mask | (values > float(hi))
            detail = f"超出范围 {lo if lo not in (None, '') else '-∞'} ~ {hi if hi not in (None, '') else '+∞'}"
        elif rtype == "regex":
            pattern = str(params.get("pattern") or "")
            if not pattern:
                return {**base, "passed": False, "failed_count": len(df), "error": "未填写正则表达式"}
            mask = ~df[column].astype("string").str.match(pattern, na=False)
            detail = "格式不匹配"
        elif rtype == "max_length":
            max_len = int(params.get("max") or 0)
            if max_len <= 0:
                return {**base, "passed": False, "failed_count": len(df), "error": "未填写最大长度"}
            mask = df[column].astype("string").str.len().fillna(0) > max_len
            detail = f"长度超过 {max_len}"
        elif rtype == "duplicate":
            cols = _columns_from_params(params, column)
            if not cols:
                return {**base, "passed": False, "failed_count": len(df), "error": "未选择组合列"}
            missing = [c for c in cols if c not in df.columns]
            if missing:
                return {**base, "passed": False, "failed_count": len(df), "error": f"字段不存在：{', '.join(missing)}"}
            mask = df.duplicated(subset=cols, keep=False)
            column = " + ".join(cols)
            base["column"] = column
            detail = "组合重复"
        else:
            return {**base, "passed": False, "failed_count": len(df), "error": f"不支持规则：{rtype}"}
    except Exception as exc:
        return {**base, "passed": False, "failed_count": len(df), "error": str(exc)}

    mask = mask.reindex(df.index, fill_value=False)
    failed = int(mask.sum())
    base.update({
        "passed": failed == 0,
        "failed_count": failed,
        "failed_pct": round(failed / max(1, len(df)) * 100, 2),
        "samples": _sample_rows(df, mask, _columns_from_params(params, column)),
        "detail": detail,
        "message": str(rule.get("message", "") or detail),
    })
    return base


def run_quality(df: pd.DataFrame, rules: list[dict]) -> dict:
    results = []
    weights_total = weights_passed = 0
    for rule in rules or []:
        result = _evaluate(df, rule)
        results.append(result)
        weight = SEVERITIES.get(result["severity"], SEVERITIES["medium"])["weight"]
        weights_total += weight
        if result["passed"]:
            weights_passed += weight
    score = round(weights_passed / max(1, weights_total) * 100, 1) if results else 100.0
    issues = [x for x in results if not x["passed"]]
    return {
        "score": score,
        "grade": "优" if score >= 95 else "良" if score >= 85 else "需关注" if score >= 70 else "高风险",
        "rules": len(results),
        "passed": len(results) - len(issues),
        "failed": len(issues),
        "rows": int(len(df)),
        "columns": int(df.shape[1]),
        "results": results,
        "issues": issues,
    }


def suggest_rules(df: pd.DataFrame) -> list[dict]:
    rules = []
    for col in df.columns:
        norm = re.sub(r"[\s\-_]", "", str(col).lower())
        series = df[col]
        if norm in {"id", "编号", "主键"} or norm.endswith("id") or norm.endswith("编号"):
            if series.notna().any():
                rules.append({"column": str(col), "type": "unique", "severity": "high", "params": {}, "message": "编号应唯一"})
        if series.isna().any() and series.notna().mean() >= 0.95:
            rules.append({"column": str(col), "type": "not_null", "severity": "medium", "params": {}, "message": "少量缺失"})
        if pd.api.types.is_numeric_dtype(series) and series.notna().any():
            lo, hi = series.min(), series.max()
            if lo >= 0:
                rules.append({"column": str(col), "type": "range", "severity": "low",
                              "params": {"min": 0}, "message": f"当前范围 {lo:g} ~ {hi:g}"})
    # 去重
    seen, out = set(), []
    for rule in rules:
        key = (rule["column"], rule["type"], json.dumps(rule.get("params", {}), sort_keys=True))
        if key not in seen:
            seen.add(key)
            out.append(rule)
    return out[:40]


def _read_profiles() -> list[dict]:
    if not QUALITY_FILE.exists():
        return []
    try:
        data = json.loads(QUALITY_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def list_quality_profiles() -> list[dict]:
    with _lock:
        return _read_profiles()


def save_quality_profile(payload: dict) -> dict:
    name = str(payload.get("name", "")).strip()
    if not name:
        raise ValueError("请填写质量规则名称")
    rules = payload.get("rules") or []
    if not isinstance(rules, list) or not rules:
        raise ValueError("至少配置一条质量规则")
    with _lock:
        items = _read_profiles()
        existing = next((x for x in items if x.get("id") == payload.get("id")), None)
        item = existing or {"id": uuid.uuid4().hex[:12], "created_at": datetime.now().isoformat(timespec="seconds")}
        item.update({"name": name, "rules": rules, "updated_at": datetime.now().isoformat(timespec="seconds")})
        if existing is None:
            items.append(item)
        else:
            items = [item if x.get("id") == item["id"] else x for x in items]
        QUALITY_FILE.parent.mkdir(parents=True, exist_ok=True)
        QUALITY_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
        return item


def get_quality_profile(profile_id: str) -> dict:
    for item in _read_profiles():
        if item.get("id") == profile_id:
            return item
    raise ValueError("质量规则不存在")


def delete_quality_profile(profile_id: str) -> bool:
    with _lock:
        items = _read_profiles()
        remain = [x for x in items if x.get("id") != profile_id]
        if len(remain) == len(items):
            return False
        QUALITY_FILE.write_text(json.dumps(remain, ensure_ascii=False, indent=2), encoding="utf-8")
        return True
