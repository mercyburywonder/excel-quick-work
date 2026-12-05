"""P0 字段映射 / 数据契约：把不同来源的列名与类型统一成可复用的标准字段。"""
from __future__ import annotations

import json
import re
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

from engine.store import WORKSPACE

MAPPINGS_FILE = WORKSPACE / "mappings.json"
FIELD_TYPES = [
    {"id": "text", "label": "文本"},
    {"id": "integer", "label": "整数"},
    {"id": "number", "label": "数值"},
    {"id": "date", "label": "日期"},
    {"id": "boolean", "label": "布尔"},
]
SEMANTIC_TYPES = [
    {"id": "id", "label": "主键 / 编号"},
    {"id": "category", "label": "分类"},
    {"id": "date", "label": "日期"},
    {"id": "amount", "label": "金额"},
    {"id": "quantity", "label": "数量"},
    {"id": "ratio", "label": "比例"},
    {"id": "text", "label": "文本"},
]

_lock = threading.RLock()

# 内置数据契约模板：用别名匹配源表，不要求源表列名完全一致。
TEMPLATES: list[dict] = [
    {
        "id": "sales", "name": "销售明细", "industry": "商业 / 零售",
        "description": "订单号、日期、区域、渠道、品类、数量、收入、成本。",
        "fields": [
            {"target": "order_id", "aliases": ["order_id", "订单号", "订单编号", "订单id", "orderno"], "type": "text", "required": True},
            {"target": "order_date", "aliases": ["order_date", "订单日期", "日期", "date", "下单日期"], "type": "date", "required": True},
            {"target": "region", "aliases": ["region", "区域", "地区", "省份", "大区"], "type": "text", "semantic": "category"},
            {"target": "channel", "aliases": ["channel", "渠道", "销售渠道"], "type": "text", "semantic": "category"},
            {"target": "category", "aliases": ["category", "品类", "产品类别", "类别"], "type": "text", "semantic": "category"},
            {"target": "product", "aliases": ["product", "产品", "商品", "产品名称"], "type": "text"},
            {"target": "qty", "aliases": ["qty", "quantity", "数量", "件数", "销量"], "type": "integer", "semantic": "quantity"},
            {"target": "unit_price", "aliases": ["unit_price", "单价", "价格", "售价"], "type": "number", "semantic": "amount"},
            {"target": "discount", "aliases": ["discount", "折扣", "优惠"], "type": "number", "semantic": "ratio"},
            {"target": "revenue", "aliases": ["revenue", "收入", "销售额", "金额", "营收"], "type": "number", "semantic": "amount"},
            {"target": "cost", "aliases": ["cost", "成本", "成本额"], "type": "number", "semantic": "amount"},
            {"target": "salesperson", "aliases": ["salesperson", "销售员", "业务员", "负责人"], "type": "text"},
        ],
    },
    {
        "id": "medical", "name": "医药临床", "industry": "医药 / 临床",
        "description": "受试者、治疗组、年龄、基线、终点、不良事件。",
        "fields": [
            {"target": "subject_id", "aliases": ["subject_id", "受试者", "受试者编号", "患者编号", "subject"], "type": "text", "required": True},
            {"target": "treatment", "aliases": ["treatment", "治疗组", "分组", "组别", "arm"], "type": "text", "semantic": "category"},
            {"target": "age", "aliases": ["age", "年龄"], "type": "integer"},
            {"target": "baseline", "aliases": ["baseline", "基线", "基线值"], "type": "number"},
            {"target": "endpoint", "aliases": ["endpoint", "终点", "终点值", "疗效"], "type": "number"},
            {"target": "adverse_event", "aliases": ["adverse_event", "不良事件", "ae", "是否不良事件"], "type": "text"},
        ],
    },
    {
        "id": "internet", "name": "互联网漏斗", "industry": "互联网 / 增长",
        "description": "渠道、曝光、点击、注册、付费、留存。",
        "fields": [
            {"target": "date", "aliases": ["date", "日期", "统计日期"], "type": "date", "required": True},
            {"target": "channel", "aliases": ["channel", "渠道", "来源"], "type": "text", "semantic": "category"},
            {"target": "impressions", "aliases": ["impressions", "曝光", "展现", "曝光量"], "type": "integer"},
            {"target": "clicks", "aliases": ["clicks", "点击", "点击量"], "type": "integer"},
            {"target": "registrations", "aliases": ["registrations", "注册", "注册量"], "type": "integer"},
            {"target": "paid_users", "aliases": ["paid_users", "付费", "付费用户", "付费人数"], "type": "integer"},
            {"target": "retention", "aliases": ["retention", "留存", "留存率"], "type": "number", "semantic": "ratio"},
        ],
    },
    {
        "id": "finance", "name": "财务 / 总账", "industry": "财务 / 集团",
        "description": "主体、期间、科目、金额、预算、实际。",
        "fields": [
            {"target": "entity", "aliases": ["entity", "主体", "公司", "法人"], "type": "text", "semantic": "category"},
            {"target": "period", "aliases": ["period", "期间", "月份", "会计期间"], "type": "text"},
            {"target": "account", "aliases": ["account", "科目", "会计科目"], "type": "text", "semantic": "category"},
            {"target": "amount", "aliases": ["amount", "金额", "发生额"], "type": "number", "semantic": "amount"},
            {"target": "budget", "aliases": ["budget", "预算", "预算金额"], "type": "number", "semantic": "amount"},
            {"target": "actual", "aliases": ["actual", "实际", "实际金额"], "type": "number", "semantic": "amount"},
            {"target": "currency", "aliases": ["currency", "币种", "货币"], "type": "text"},
        ],
    },
]


def field_types() -> list[dict]:
    return FIELD_TYPES


def templates() -> list[dict]:
    return TEMPLATES


def get_template(template_id: str) -> dict:
    for item in TEMPLATES:
        if item["id"] == template_id:
            return item
    raise ValueError("映射模板不存在")


def _norm(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"[\s\-_/（）()【】\[\]]+", "", text)
    return text


def _unique_columns(columns: list[str]) -> list[str]:
    used: set[str] = set()
    out: list[str] = []
    for col in columns:
        base = re.sub(r"\s+", "_", str(col).strip()) or "field"
        candidate = base
        n = 2
        while candidate in used:
            candidate = f"{base}_{n}"
            n += 1
        used.add(candidate)
        out.append(candidate)
    return out


def _infer_type(series: pd.Series) -> str:
    if pd.api.types.is_bool_dtype(series):
        return "boolean"
    if pd.api.types.is_integer_dtype(series):
        return "integer"
    if pd.api.types.is_numeric_dtype(series):
        return "number"
    if pd.api.types.is_datetime64_any_dtype(series):
        return "date"
    sample = series.dropna().astype(str).head(50)
    if len(sample):
        parsed = pd.to_datetime(sample, errors="coerce", format="mixed")
        if parsed.notna().mean() >= 0.9:
            return "date"
        nums = pd.to_numeric(sample.str.replace(r"[,，¥￥元%\s]", "", regex=True), errors="coerce")
        if nums.notna().mean() >= 0.9:
            return "number"
    return "text"


def infer_mapping(df: pd.DataFrame) -> dict:
    rules = []
    for col in df.columns:
        rules.append({
            "source": str(col),
            "target": _unique_columns([str(col)])[0],
            "type": _infer_type(df[col]),
            "semantic": "",
            "required": False,
            "date_format": "",
        })
    return {"rules": rules, "matched": len(rules), "unmatched": []}


def match_template(df: pd.DataFrame, template_id: str) -> dict:
    tpl = get_template(template_id)
    source_map = {_norm(c): str(c) for c in df.columns}
    rules, unmatched = [], []
    used_sources: set[str] = set()
    for field in tpl["fields"]:
        source = next((source_map[_norm(a)] for a in field.get("aliases", []) if _norm(a) in source_map), None)
        if source is None:
            unmatched.append(field["target"])
            continue
        used_sources.add(source)
        rules.append({
            "source": source,
            "target": field["target"],
            "type": field.get("type", "text"),
            "semantic": field.get("semantic", ""),
            "required": bool(field.get("required", False)),
            "date_format": field.get("date_format", ""),
        })
    extras = [str(c) for c in df.columns if str(c) not in used_sources]
    return {
        "template": tpl,
        "rules": rules,
        "matched": len(rules),
        "unmatched": unmatched,
        "extra_source_columns": extras,
        "coverage": round(len(rules) / max(1, len(tpl["fields"])) * 100, 1),
    }


def _coerce(series: pd.Series, field_type: str, date_format: str = "") -> tuple[pd.Series, int]:
    """返回转换后的列与失败数量。"""
    before = series.notna().sum()
    if field_type == "text":
        out = series.where(series.notna(), None)
        out = out.map(lambda x: str(x).strip() if x is not None and not (isinstance(x, float) and pd.isna(x)) else None)
        return out, 0
    if field_type == "integer":
        cleaned = series.astype("string").str.replace(r"[,，¥￥元%\s]", "", regex=True)
        nums = pd.to_numeric(cleaned, errors="coerce")
        out = nums.round().astype("Int64")
        return out, int(before - out.notna().sum())
    if field_type == "number":
        cleaned = series.astype("string").str.replace(r"[,，¥￥元%\s]", "", regex=True)
        out = pd.to_numeric(cleaned, errors="coerce")
        return out, int(before - out.notna().sum())
    if field_type == "date":
        out = pd.to_datetime(series, errors="coerce", format=date_format or None)
        return out, int(before - out.notna().sum())
    if field_type == "boolean":
        def to_bool(value):
            if value is None or (isinstance(value, float) and pd.isna(value)):
                return None
            text = str(value).strip().lower()
            if text in {"1", "true", "yes", "y", "是", "有", "不良事件"}:
                return True
            if text in {"0", "false", "no", "n", "否", "无"}:
                return False
            return None
        out = series.map(to_bool).astype("boolean")
        return out, int(before - out.notna().sum())
    return series, 0


def _normalize_rules(rules: list[dict]) -> list[dict]:
    out, targets = [], set()
    for raw in rules or []:
        source = str(raw.get("source", "")).strip()
        target = str(raw.get("target", "")).strip()
        if not source or not target:
            continue
        if target in targets:
            raise ValueError(f"目标字段重复：{target}")
        targets.add(target)
        out.append({
            "source": source,
            "target": target,
            "type": raw.get("type") if raw.get("type") in {x["id"] for x in FIELD_TYPES} else "text",
            "semantic": str(raw.get("semantic", "")),
            "required": bool(raw.get("required", False)),
            "date_format": str(raw.get("date_format", "")),
        })
    if not out:
        raise ValueError("至少配置一条字段映射")
    return out


def apply_mapping(df: pd.DataFrame, rules: list[dict], *, keep_unmapped: bool = True) -> tuple[pd.DataFrame, dict]:
    norm = _normalize_rules(rules)
    used_sources: set[str] = set()
    output: dict[str, pd.Series] = {}
    missing_sources, invalid, renamed = [], {}, []

    for rule in norm:
        source = rule["source"]
        if source not in df.columns:
            if rule["required"]:
                missing_sources.append(source)
            continue
        used_sources.add(source)
        values, failed = _coerce(df[source], rule["type"], rule["date_format"])
        if failed:
            invalid[rule["target"]] = failed
        output[rule["target"]] = values
        renamed.append({"source": source, "target": rule["target"], "type": rule["type"]})

    if missing_sources:
        raise ValueError(f"缺少必需源字段：{', '.join(missing_sources)}")

    required_invalid = []
    for rule in norm:
        if rule["required"] and rule["source"] in df.columns:
            values = output.get(rule["target"])
            if values is not None and values.isna().any():
                required_invalid.append({"target": rule["target"], "missing": int(values.isna().sum())})
    # 必需字段的“值”缺失交给质量规则判断；映射阶段只阻断源字段缺失。

    result = pd.DataFrame(output, index=df.index)
    if keep_unmapped:
        extras = [c for c in df.columns if c not in used_sources and c not in result.columns]
        if extras:
            result = pd.concat([result, df[extras]], axis=1)
    log = {
        "renamed": renamed,
        "missing_sources": missing_sources,
        "invalid": invalid,
        "required_invalid": required_invalid,
        "dropped_source_columns": [str(c) for c in df.columns if c not in used_sources and not keep_unmapped],
        "rows_before": int(len(df)),
        "rows_after": int(len(result)),
        "columns_before": int(df.shape[1]),
        "columns_after": int(result.shape[1]),
    }
    return result, log


def apply_template(df: pd.DataFrame, template_id: str, *, keep_unmapped: bool = True) -> tuple[pd.DataFrame, dict]:
    match = match_template(df, template_id)
    if not match["rules"]:
        raise ValueError("模板没有匹配到任何字段")
    out, log = apply_mapping(df, match["rules"], keep_unmapped=keep_unmapped)
    log.update({
        "template": match["template"],
        "matched": match["matched"],
        "unmatched": match["unmatched"],
        "coverage": match["coverage"],
        "extra_source_columns": match["extra_source_columns"],
    })
    return out, log


def _read_profiles() -> list[dict]:
    if not MAPPINGS_FILE.exists():
        return []
    try:
        data = json.loads(MAPPINGS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def list_mapping_profiles() -> list[dict]:
    with _lock:
        return _read_profiles()


def save_mapping_profile(payload: dict) -> dict:
    name = str(payload.get("name", "")).strip()
    if not name:
        raise ValueError("请填写映射名称")
    rules = _normalize_rules(payload.get("rules") or [])
    with _lock:
        items = _read_profiles()
        existing = next((x for x in items if x.get("id") == payload.get("id")), None)
        item = existing or {"id": uuid.uuid4().hex[:12], "created_at": datetime.now().isoformat(timespec="seconds")}
        item.update({
            "name": name,
            "template_id": str(payload.get("template_id", "")),
            "rules": rules,
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        })
        if existing is None:
            items.append(item)
        else:
            items = [item if x.get("id") == item["id"] else x for x in items]
        MAPPINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        MAPPINGS_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
        return item


def get_mapping_profile(profile_id: str) -> dict:
    for item in _read_profiles():
        if item.get("id") == profile_id:
            return item
    raise ValueError("映射配置不存在")


def delete_mapping_profile(profile_id: str) -> bool:
    with _lock:
        items = _read_profiles()
        remain = [x for x in items if x.get("id") != profile_id]
        if len(remain) == len(items):
            return False
        MAPPINGS_FILE.write_text(json.dumps(remain, ensure_ascii=False, indent=2), encoding="utf-8")
        return True
