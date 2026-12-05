"""通用工具：JSON 序列化、表格封装、统计辅助。"""
from __future__ import annotations

import math
from datetime import date, datetime
from decimal import Decimal
from typing import Any

import numpy as np
import pandas as pd


def to_jsonable(obj: Any) -> Any:
    """把 numpy/pandas/Decimal/NaN 转成浏览器可消费的 JSON 值。"""
    if obj is None:
        return None
    if isinstance(obj, (np.bool_,)):
        return bool(obj)
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating,)):
        val = float(obj)
        return None if math.isnan(val) or math.isinf(val) else val
    if isinstance(obj, (float,)):
        return None if math.isnan(obj) or math.isinf(obj) else obj
    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, (pd.Timestamp, datetime, date, np.datetime64)):
        try:
            ts = pd.Timestamp(obj)
            if ts.tz is not None:
                ts = ts.tz_localize(None)
            return ts.isoformat(sep=" ")
        except Exception:
            return str(obj)
    if isinstance(obj, pd.Timedelta):
        return str(obj)
    if isinstance(obj, dict):
        return {str(k): to_jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set, np.ndarray, pd.Series, pd.Index)):
        return [to_jsonable(v) for v in obj]
    if obj is pd.NA or obj is pd.NaT:
        return None
    try:
        if pd.isna(obj):
            return None
    except Exception:
        pass
    return obj


def table(df: pd.DataFrame, index: bool = False, max_rows: int | None = None,
          name: str = "") -> dict:
    """把 DataFrame 转为 {name, columns, rows, row_count} 的前端表格结构。"""
    if df is None:
        return {"name": name, "columns": [], "rows": [], "row_count": 0}
    view = df.head(max_rows) if max_rows else df
    if index:
        view = view.reset_index()
    cols = [str(c) for c in view.columns]
    rows = [[to_jsonable(v) for v in rec] for rec in view.itertuples(index=False, name=None)]
    return {"name": name, "columns": cols, "rows": rows, "row_count": int(len(df))}


def series_table(values: dict[str, Any], index_name: str = "指标", value_name: str = "数值") -> dict:
    df = pd.DataFrame({index_name: list(values.keys()), value_name: list(values.values())})
    return table(df)


def safe_float(value: Any, default: float | None = None) -> float | None:
    try:
        out = float(value)
        if math.isnan(out) or math.isinf(out):
            return default
        return out
    except Exception:
        return default


def fmt_num(value: Any, digits: int = 4) -> str:
    v = safe_float(value)
    if v is None:
        return "—"
    if abs(v) >= 1_000_000:
        return f"{v:,.0f}"
    if abs(v) >= 1000:
        return f"{v:,.2f}"
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.{digits}g}"


def fmt_p(p: Any) -> str:
    v = safe_float(p)
    if v is None:
        return "—"
    if v < 0.0001:
        return "<0.0001"
    return f"{v:.4f}"


def stars(p: Any) -> str:
    v = safe_float(p)
    if v is None:
        return ""
    if v < 0.001:
        return "***"
    if v < 0.01:
        return "**"
    if v < 0.05:
        return "*"
    return ""


def p_text(p: Any, alpha: float = 0.05) -> str:
    v = safe_float(p)
    if v is None:
        return "无法计算 p 值"
    if v < alpha:
        return f"p = {fmt_p(v)} < {alpha}，差异具有统计学意义"
    return f"p = {fmt_p(v)} ≥ {alpha}，未发现统计学显著差异"


def is_text_series(s: pd.Series) -> bool:
    """兼容 pandas 2.x object 与 pandas 3.x str/string dtype。"""
    dtype = s.dtype
    return bool(
        pd.api.types.is_object_dtype(dtype)
        or pd.api.types.is_string_dtype(dtype)
        or isinstance(dtype, pd.CategoricalDtype)
    )


def numeric_columns(df: pd.DataFrame) -> list[str]:
    return [str(c) for c in df.select_dtypes(include=[np.number]).columns]


def categorical_columns(df: pd.DataFrame, max_unique: int = 50) -> list[str]:
    out = []
    for c in df.columns:
        s = df[c]
        if is_text_series(s) or str(s.dtype) == "bool":
            if s.nunique(dropna=True) <= max_unique:
                out.append(str(c))
    return out


def ensure_numeric(df: pd.DataFrame, cols: list[str]) -> tuple[pd.DataFrame, list[str]]:
    """尽力把列转为数值，返回转换后的 df 与失败列。"""
    out = df.copy()
    failed = []
    for c in cols:
        if c not in out.columns:
            failed.append(c)
            continue
        before = out[c]
        conv = pd.to_numeric(
            before.astype(str).str.replace(",", "", regex=False).str.replace("¥", "", regex=False)
            .str.replace("￥", "", regex=False).str.replace("%", "", regex=False).str.strip(),
            errors="coerce",
        )
        # 百分号列换算为小数
        pct = before.astype(str).str.contains("%", regex=False).any()
        if pct:
            conv = conv / 100.0
        if conv.notna().sum() == 0 and before.notna().sum() > 0:
            failed.append(c)
        else:
            out[c] = conv
    return out, failed


def safe_name(name: str) -> str:
    bad = '<>:"/\\|?*'
    out = "".join("_" if ch in bad else ch for ch in str(name)).strip()
    return out[:80] or "dataset"


def compact_dict(d: dict) -> dict:
    return {k: v for k, v in d.items() if v is not None}
