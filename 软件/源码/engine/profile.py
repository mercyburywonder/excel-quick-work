"""数据体检：质量评分、列画像、问题清单与清洗建议。"""
from __future__ import annotations

import re
from typing import Any

import numpy as np
import pandas as pd

from .utils import is_text_series, safe_float, to_jsonable

NULL_TOKENS = {"", "nan", "none", "null", "na", "n/a", "NULL", "None", "NaN", "-", "—"}


def _is_null_token(s: pd.Series) -> pd.Series:
    return s.astype(str).str.strip().str.lower().isin({x.lower() for x in NULL_TOKENS})


def column_profile(df: pd.DataFrame, col: str) -> dict:
    s = df[col]
    n = len(s)
    missing = int(s.isna().sum())
    if is_text_series(s):
        raw = s.astype(str)
        blank_like = int((_is_null_token(s) & ~s.isna()).sum())
        ws = int(raw.str.strip().ne(raw).sum())
    else:
        blank_like = 0
        ws = 0
    non_null = s.dropna()
    out: dict[str, Any] = {
        "column": str(col),
        "dtype": str(s.dtype),
        "missing": missing,
        "missing_pct": round(missing / n * 100, 2) if n else 0,
        "blank_like": blank_like,
        "whitespace": ws,
        "unique": int(s.nunique(dropna=True)),
        "unique_pct": round(s.nunique(dropna=True) / max(1, n) * 100, 2),
        "zeros": int((pd.to_numeric(s, errors="coerce") == 0).sum()) if pd.api.types.is_numeric_dtype(s) else 0,
        "negative": int((pd.to_numeric(s, errors="coerce") < 0).sum()) if pd.api.types.is_numeric_dtype(s) else 0,
    }
    if pd.api.types.is_numeric_dtype(s) and len(non_null):
        q1, q3 = non_null.quantile([0.25, 0.75])
        iqr = q3 - q1
        outlier = int(((non_null < q1 - 1.5 * iqr) | (non_null > q3 + 1.5 * iqr)).sum()) if iqr > 0 else 0
        out.update({
            "kind": "numeric",
            "min": safe_float(non_null.min()),
            "max": safe_float(non_null.max()),
            "mean": safe_float(non_null.mean()),
            "std": safe_float(non_null.std()),
            "median": safe_float(non_null.median()),
            "q1": safe_float(q1),
            "q3": safe_float(q3),
            "outliers": outlier,
            "outlier_pct": round(outlier / len(non_null) * 100, 2),
        })
    elif pd.api.types.is_datetime64_any_dtype(s) and len(non_null):
        out.update({
            "kind": "date",
            "min": to_jsonable(non_null.min()),
            "max": to_jsonable(non_null.max()),
            "range_days": int((non_null.max() - non_null.min()).days),
        })
    else:
        vc = s.astype(str).str.strip().replace({"": "(空白)"}).value_counts().head(6)
        out.update({
            "kind": "text",
            "top_values": [{"value": str(k), "count": int(v)} for k, v in vc.items()],
            "examples": [str(x) for x in non_null.astype(str).head(5).tolist()],
        })
        # 混合类型检测
        text = s.astype(str).str.strip()
        nonempty = text[~text.str.lower().isin({x.lower() for x in NULL_TOKENS})]
        if len(nonempty):
            num_ratio = pd.to_numeric(nonempty.str.replace(",", "", regex=False)
                                      .str.replace("¥", "", regex=False).str.rstrip("%"),
                                      errors="coerce").notna().mean()
            if 0.15 < num_ratio < 0.95:
                out["mixed_type"] = True
                out["numeric_ratio"] = round(float(num_ratio) * 100, 1)
    return out


def profile(df: pd.DataFrame) -> dict:
    n, m = len(df), len(df.columns)
    duplicate_rows = int(df.duplicated().sum())
    columns = [column_profile(df, c) for c in df.columns]
    missing_cells = int(df.isna().sum().sum())
    total_cells = max(1, n * m)
    constant_cols = [c["column"] for c in columns if c["unique"] <= 1 and n > 0]
    mixed_cols = [c["column"] for c in columns if c.get("mixed_type")]
    ws_cols = [c["column"] for c in columns if c.get("whitespace", 0) > 0]
    outlier_cols = [c for c in columns if c.get("outliers", 0) > 0]

    completeness = 100 * (1 - missing_cells / total_cells)
    uniqueness = 100 * (1 - duplicate_rows / max(1, n))
    constant_penalty = min(20, len(constant_cols) * 4)
    mixed_penalty = min(15, len(mixed_cols) * 3)
    whitespace_penalty = min(10, len(ws_cols) * 1.5)
    outlier_pct = sum(c.get("outlier_pct", 0) for c in outlier_cols) / max(1, len(columns))
    outlier_penalty = min(12, outlier_pct * 0.4)
    score = max(0, min(100, 0.45 * completeness + 0.25 * uniqueness +
                      0.15 * (100 - constant_penalty - mixed_penalty - whitespace_penalty) +
                      0.15 * (100 - outlier_penalty)))

    issues = []
    if duplicate_rows:
        issues.append({"level": "warn", "type": "重复行", "count": duplicate_rows,
                       "message": f"发现 {duplicate_rows} 行完全重复，建议去重"})
    if missing_cells:
        issues.append({"level": "warn", "type": "缺失值", "count": missing_cells,
                       "message": f"共 {missing_cells} 个缺失单元格（{missing_cells / total_cells * 100:.1f}%），需按列处理"})
    if constant_cols:
        issues.append({"level": "info", "type": "常量列", "count": len(constant_cols),
                       "message": "常量列不携带信息：" + "、".join(constant_cols[:5])})
    if mixed_cols:
        issues.append({"level": "warn", "type": "混合类型", "count": len(mixed_cols),
                       "message": "数字与文本混排：" + "、".join(mixed_cols[:5])})
    if ws_cols:
        issues.append({"level": "info", "type": "空白字符", "count": len(ws_cols),
                       "message": "存在首尾空格：" + "、".join(ws_cols[:5])})
    if outlier_cols:
        issues.append({"level": "info", "type": "异常值", "count": sum(c["outliers"] for c in outlier_cols),
                       "message": "IQR 规则检出异常值：" + "、".join(c["column"] for c in outlier_cols[:5])})
    high_card = [c["column"] for c in columns if c["unique_pct"] > 90 and c["unique"] > 20]
    if high_card:
        issues.append({"level": "info", "type": "高基数", "count": len(high_card),
                       "message": "高基数列（更可能是 ID）：" + "、".join(high_card[:5])})

    return {
        "rows": n, "columns": m,
        "missing_cells": missing_cells,
        "missing_pct": round(missing_cells / total_cells * 100, 2),
        "duplicate_rows": duplicate_rows,
        "duplicate_pct": round(duplicate_rows / max(1, n) * 100, 2),
        "quality_score": round(float(score), 1),
        "grade": "优秀" if score >= 90 else "良好" if score >= 75 else "需清洗" if score >= 60 else "较差",
        "constant_columns": constant_cols,
        "mixed_columns": mixed_cols,
        "whitespace_columns": ws_cols,
        "columns": columns,
        "issues": issues,
        "suggestions": build_suggestions(df, columns, duplicate_rows, mixed_cols, ws_cols),
    }


def build_suggestions(df: pd.DataFrame, columns: list[dict], duplicate_rows: int,
                      mixed_cols: list[str], ws_cols: list[str]) -> list[dict]:
    out = []
    if ws_cols:
        out.append({"action": "trim_text", "label": "去除文本首尾空格", "columns": ws_cols})
    if mixed_cols:
        out.append({"action": "type_convert", "label": "统一混合类型列", "columns": mixed_cols})
    if duplicate_rows:
        out.append({"action": "drop_duplicates", "label": f"删除 {duplicate_rows} 行重复记录", "columns": []})
    miss = [c for c in columns if c["missing"] > 0]
    if miss:
        out.append({"action": "missing", "label": "按列填补或删除缺失值",
                    "columns": [c["column"] for c in miss]})
    out.append({"action": "empty_to_nan", "label": "把空字符串/占位符统一为缺失值", "columns": []})
    out.append({"action": "drop_empty", "label": "删除全空行与全空列", "columns": []})
    return out


def column_kinds(df: pd.DataFrame) -> dict[str, str]:
    out = {}
    for c in df.columns:
        s = df[c]
        if pd.api.types.is_numeric_dtype(s):
            out[str(c)] = "numeric"
        elif pd.api.types.is_datetime64_any_dtype(s):
            out[str(c)] = "date"
        elif s.nunique(dropna=True) <= 20:
            out[str(c)] = "category"
        else:
            out[str(c)] = "text"
    return out
