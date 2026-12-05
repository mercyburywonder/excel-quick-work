"""可配置的数据清洗流水线。"""
from __future__ import annotations

from typing import Any

import numpy as np
import pandas as pd

from .io_utils import normalize_columns
from .utils import is_text_series, safe_float

NULLS = ["", "nan", "none", "null", "na", "n/a", "-", "—", "NULL", "None", "NaN"]


def _log(log: list, step: str, detail: str, df: pd.DataFrame, before: tuple[int, int]) -> None:
    log.append({
        "step": step,
        "detail": detail,
        "rows_before": before[0],
        "rows_after": int(len(df)),
        "cols_before": before[1],
        "cols_after": int(len(df.columns)),
    })


def _coerce_numeric(s: pd.Series) -> pd.Series:
    txt = s.astype(str).str.strip()
    txt = txt.str.replace(",", "", regex=False).str.replace("¥", "", regex=False)
    txt = txt.str.replace("￥", "", regex=False).str.replace("元", "", regex=False)
    txt = txt.str.replace(" ", "", regex=False)
    pct = txt.str.endswith("%")
    out = pd.to_numeric(txt.str.rstrip("%").replace({"": None, "nan": None, "None": None}),
                        errors="coerce")
    out.loc[pct] = out.loc[pct] / 100.0
    return out


def _coerce_datetime(s: pd.Series) -> pd.Series:
    txt = s.astype(str).str.strip().replace({"": None, "nan": None, "None": None})
    return pd.to_datetime(txt, errors="coerce", format="mixed")


def apply_cleaning(df: pd.DataFrame, config: dict) -> tuple[pd.DataFrame, list[dict], dict]:
    """执行清洗配置。返回 (清洗后数据, 步骤日志, 统计摘要)。"""
    out = df.copy()
    log: list[dict] = []
    stats: dict[str, Any] = {"missing_filled": 0, "outliers": 0, "rows_removed": 0}

    # 1. 重命名
    rename = config.get("rename") or {}
    if rename:
        before = (len(out), len(out.columns))
        actual = {k: v for k, v in rename.items() if k in out.columns and v}
        if actual:
            out = out.rename(columns=actual)
            _log(log, "重命名列", "、".join(f"{k}→{v}" for k, v in actual.items()), out, before)

    # 2. 表头规范化
    if config.get("normalize_headers"):
        before = (len(out), len(out.columns))
        old = list(out.columns)
        out = normalize_columns(out)
        changed = sum(1 for a, b in zip(old, out.columns) if str(a) != str(b))
        if changed:
            _log(log, "规范表头", f"规范化 {changed} 个列名（去空格/去重名）", out, before)

    # 3. 文本清理
    if config.get("trim_text"):
        before = (len(out), len(out.columns))
        n = 0
        for c in out.columns:
            if is_text_series(out[c]):
                s = out[c].astype("string")
                stripped = s.str.strip()
                n += int((s.ne(stripped) & s.notna()).sum())
                out[c] = stripped
        if n:
            _log(log, "去除空格", f"清理 {n} 个首尾空白字符", out, before)

    if config.get("empty_to_nan"):
        before = (len(out), len(out.columns))
        n = 0
        for c in out.columns:
            if is_text_series(out[c]):
                mask = out[c].astype(str).str.strip().str.lower().isin([x.lower() for x in NULLS])
                n += int((mask & out[c].notna()).sum())
                out.loc[mask, c] = np.nan
        if n:
            _log(log, "空值统一", f"把 {n} 个空串/占位符转为缺失值", out, before)

    # 4. 删除列
    drop_cols = [c for c in (config.get("drop_columns") or []) if c in out.columns]
    if drop_cols:
        before = (len(out), len(out.columns))
        out = out.drop(columns=drop_cols)
        _log(log, "删除列", "、".join(drop_cols), out, before)

    # 5. 类型转换
    for c, kind in (config.get("type_convert") or {}).items():
        if c not in out.columns:
            continue
        before = (len(out), len(out.columns))
        if kind == "numeric":
            out[c] = _coerce_numeric(out[c])
        elif kind == "datetime":
            out[c] = _coerce_datetime(out[c])
        elif kind == "string":
            out[c] = out[c].astype("string")
        elif kind == "category":
            out[c] = out[c].astype("category")
        _log(log, "类型转换", f"{c} → {kind}", out, before)

    # 6. 值替换
    for item in config.get("replace") or []:
        c, old, new = item.get("column"), item.get("old"), item.get("new")
        if c not in out.columns or old is None:
            continue
        before = (len(out), len(out.columns))
        if item.get("regex"):
            mask = out[c].astype(str).str.contains(str(old), regex=True, na=False)
        else:
            mask = out[c].astype(str) == str(old)
        n = int(mask.sum())
        if n:
            out.loc[mask, c] = new
            _log(log, "值替换", f"{c}：{old} → {new}（{n} 处）", out, before)

    # 7. 行过滤
    for f in config.get("filter") or []:
        c, op = f.get("column"), f.get("op", "==")
        if c not in out.columns:
            continue
        before = (len(out), len(out.columns))
        val = f.get("value")
        s = out[c]
        try:
            if op == "==":
                mask = s == val
            elif op == "!=":
                mask = s != val
            elif op in (">", ">=", "<", "<="):
                num = pd.to_numeric(s, errors="coerce") if not pd.api.types.is_numeric_dtype(s) else s
                mask = {">": num > float(val), ">=": num >= float(val),
                        "<": num < float(val), "<=": num <= float(val)}[op]
            elif op == "contains":
                mask = s.astype(str).str.contains(str(val), na=False)
            elif op == "in":
                mask = s.isin(val if isinstance(val, list) else [val])
            elif op == "notin":
                mask = ~s.isin(val if isinstance(val, list) else [val])
            elif op == "isna":
                mask = s.isna()
            elif op == "notna":
                mask = s.notna()
            else:
                continue
            removed = int((~mask.fillna(False)).sum())
            out = out[mask.fillna(False)]
            stats["rows_removed"] += removed
            _log(log, "行过滤", f"{c} {op} {val}，删除 {removed} 行", out, before)
        except Exception as exc:  # noqa: BLE001
            log.append({"step": "行过滤", "detail": f"跳过 {c}：{exc}", "rows_before": len(out),
                        "rows_after": len(out), "cols_before": len(out.columns), "cols_after": len(out.columns)})

    # 8. 缺失值
    for item in config.get("missing") or []:
        c, strategy = item.get("column"), item.get("strategy", "median")
        if c not in out.columns:
            continue
        before = (len(out), len(out.columns))
        s = out[c]
        n_missing = int(s.isna().sum())
        if n_missing == 0:
            continue
        filled = 0
        if strategy == "drop":
            out = out[out[c].notna()]
            filled = n_missing
        elif strategy in ("mean", "median"):
            num = pd.to_numeric(s, errors="coerce")
            value = num.median() if strategy == "median" else num.mean()
            if pd.isna(value):
                mode = s.mode(dropna=True)
                value = mode.iloc[0] if len(mode) else item.get("value")
            if value is not None and not pd.isna(value):
                out[c] = s.fillna(value)
                filled = n_missing
        elif strategy == "mode":
            mode = s.mode(dropna=True)
            if len(mode):
                out[c] = s.fillna(mode.iloc[0])
                filled = n_missing
        elif strategy in ("constant", "unknown"):
            value = item.get("value", "未知" if strategy == "unknown" else "")
            out[c] = s.fillna(value)
            filled = n_missing
        elif strategy == "ffill":
            out[c] = s.ffill()
            filled = n_missing - int(out[c].isna().sum())
        elif strategy == "bfill":
            out[c] = s.bfill()
            filled = n_missing - int(out[c].isna().sum())
        elif strategy == "zero":
            out[c] = s.fillna(0)
            filled = n_missing
        else:
            continue
        stats["missing_filled"] += filled
        _log(log, "缺失值", f"{c}：{strategy}，处理 {filled} 个", out, before)

    # 9. 异常值
    for item in config.get("outliers") or []:
        c = item.get("column")
        if c not in out.columns:
            continue
        before = (len(out), len(out.columns))
        num = pd.to_numeric(out[c], errors="coerce")
        valid = num.dropna()
        if len(valid) < 4:
            continue
        method = item.get("method", "iqr")
        action = item.get("action", "clip")
        if method == "zscore":
            th = float(item.get("threshold", 3))
            mu, sd = valid.mean(), valid.std()
            if sd == 0:
                continue
            lo, hi = mu - th * sd, mu + th * sd
        else:
            th = float(item.get("threshold", 1.5))
            q1, q3 = valid.quantile([0.25, 0.75])
            iqr = q3 - q1
            if iqr == 0:
                continue
            lo, hi = q1 - th * iqr, q3 + th * iqr
        mask = (num < lo) | (num > hi)
        n = int(mask.sum())
        if n == 0:
            continue
        if action == "remove":
            out = out[~mask.fillna(False)]
            stats["rows_removed"] += n
            detail = f"{c}：按 {method} 删除 {n} 行"
        elif action == "winsor":
            p1, p99 = valid.quantile([0.01, 0.99])
            out[c] = num.clip(p1, p99)
            detail = f"{c}：1%/99% 缩尾 {n} 个"
        else:
            out[c] = num.clip(lo, hi)
            detail = f"{c}：按 {method} 截断到 [{safe_float(lo)}, {safe_float(hi)}]，{n} 个"
        stats["outliers"] += n
        _log(log, "异常值", detail, out, before)

    # 10. 去重
    if config.get("drop_duplicates"):
        before = (len(out), len(out.columns))
        subset = [c for c in (config.get("duplicate_subset") or []) if c in out.columns]
        n0 = len(out)
        out = out.drop_duplicates(subset=subset or None, keep=config.get("duplicate_keep", "first"))
        removed = n0 - len(out)
        if removed:
            stats["rows_removed"] += removed
            _log(log, "去重", f"删除 {removed} 行重复记录", out, before)

    # 11. 空行空列
    if config.get("drop_empty_rows", True):
        before = (len(out), len(out.columns))
        n0 = len(out)
        out = out.dropna(axis=0, how="all")
        if n0 != len(out):
            stats["rows_removed"] += n0 - len(out)
            _log(log, "删除空行", f"删除 {n0 - len(out)} 行", out, before)
    if config.get("drop_empty_cols", True):
        before = (len(out), len(out.columns))
        n0 = len(out.columns)
        out = out.dropna(axis=1, how="all")
        if n0 != len(out.columns):
            _log(log, "删除空列", f"删除 {n0 - len(out.columns)} 列", out, before)

    out = out.reset_index(drop=True)
    stats["rows_before"] = int(len(df))
    stats["rows_after"] = int(len(out))
    stats["cols_before"] = int(len(df.columns))
    stats["cols_after"] = int(len(out.columns))
    return out, log, stats


def auto_config(df: pd.DataFrame) -> dict:
    """保守的自动清洗配置：只做低风险操作，不擅自插补/缩尾。"""
    type_convert = {}
    for c in df.columns:
        s = df[c]
        if is_text_series(s):
            txt = s.astype(str).str.strip()
            nonempty = txt[~txt.str.lower().isin([x.lower() for x in NULLS])]
            if len(nonempty) == 0:
                continue
            num = pd.to_numeric(nonempty.str.replace(",", "", regex=False)
                                .str.replace("¥", "", regex=False).str.rstrip("%"),
                                errors="coerce")
            ratio = num.notna().mean()
            if 0.5 <= ratio < 0.98:
                type_convert[c] = "numeric"
            elif any(h in str(c).lower() for h in ("date", "日期", "时间")):
                type_convert[c] = "datetime"
    return {
        "normalize_headers": True,
        "trim_text": True,
        "empty_to_nan": True,
        "drop_empty_rows": True,
        "drop_empty_cols": True,
        "drop_duplicates": True,
        "type_convert": type_convert,
    }


def build_config_from_options(options: dict, df: pd.DataFrame) -> dict:
    """把前端简化选项转成完整配置。"""
    cfg = {
        "normalize_headers": bool(options.get("normalize_headers", True)),
        "trim_text": bool(options.get("trim_text", True)),
        "empty_to_nan": bool(options.get("empty_to_nan", True)),
        "drop_empty_rows": bool(options.get("drop_empty_rows", True)),
        "drop_empty_cols": bool(options.get("drop_empty_cols", True)),
        "drop_duplicates": bool(options.get("drop_duplicates", True)),
        "drop_columns": options.get("drop_columns") or [],
        "type_convert": options.get("type_convert") or {},
        "missing": options.get("missing") or [],
        "outliers": options.get("outliers") or [],
        "filter": options.get("filter") or [],
        "replace": options.get("replace") or [],
    }
    if options.get("auto"):
        auto = auto_config(df)
        auto.update({k: v for k, v in cfg.items() if v not in (None, [], {}, False)})
        # 自动配置不覆盖用户显式给出的高级配置
        for key in ("type_convert", "missing", "outliers", "filter", "replace"):
            if options.get(key):
                auto[key] = options[key]
        cfg = auto
    return cfg
