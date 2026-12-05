"""数据透视表引擎（pandas 实现，可导出到 Excel）。"""
from __future__ import annotations

from typing import Any

import numpy as np
import pandas as pd

from .utils import safe_float, table, to_jsonable

AGG_LABELS = {
    "sum": "求和", "mean": "平均值", "count": "计数", "nunique": "去重计数",
    "min": "最小值", "max": "最大值", "median": "中位数", "std": "标准差", "var": "方差",
}


def agg_callable(name: str):
    name = (name or "sum").lower()
    if name == "nunique":
        return lambda s: s.nunique(dropna=True)
    if name in ("sum", "mean", "count", "min", "max", "median", "std", "var"):
        return name
    return "sum"


def add_date_grain(df: pd.DataFrame, column: str, grain: str) -> tuple[pd.DataFrame, str]:
    out = df.copy()
    s = pd.to_datetime(out[column], errors="coerce")
    label = f"{column}_{ {'day':'日','week':'周','month':'月','quarter':'季度','year':'年'}.get(grain, grain) }"
    if grain == "week":
        out[label] = s.dt.to_period("W").astype(str)
    elif grain == "quarter":
        out[label] = s.dt.to_period("Q").astype(str)
    elif grain == "year":
        out[label] = s.dt.year.astype("Int64")
    elif grain == "day":
        out[label] = s.dt.strftime("%Y-%m-%d")
    else:
        out[label] = s.dt.strftime("%Y-%m")
    return out, label


def build_pivot(df: pd.DataFrame, rows: list[str], cols: list[str], values: list[str],
                aggfunc: str = "sum", fill_value: float | None = 0,
                margins: bool = True, margins_name: str = "总计",
                date_grain: str | None = None, date_column: str | None = None,
                sort_by_total: bool = False) -> dict:
    rows = [r for r in (rows or []) if r in df.columns]
    cols = [c for c in (cols or []) if c in df.columns and c not in rows]
    values = [v for v in (values or []) if v in df.columns]
    if not values:
        raise ValueError("至少选择一个数值字段")
    work = df.copy()
    if date_grain and date_column and date_column in work.columns:
        work, derived = add_date_grain(work, date_column, date_grain)
        rows = [derived if r == date_column else r for r in rows]
        cols = [derived if c == date_column else c for c in cols]
    if not rows and not cols:
        work["_全部"] = "全部"
        rows = ["_全部"]
    if not rows:
        work["_全部"] = "全部"
        rows = ["_全部"]

    agg = agg_callable(aggfunc)
    try:
        pv = pd.pivot_table(
            work, index=rows, columns=cols or None, values=values,
            aggfunc=agg, fill_value=fill_value, margins=margins,
            margins_name=margins_name, observed=True, dropna=True,
        )
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"透视失败：{exc}") from exc

    if isinstance(pv, pd.Series):
        pv = pv.to_frame(name=values[0] if len(values) == 1 else "值")
    # 多值字段产生 MultiIndex 列，扁平化
    if isinstance(pv.columns, pd.MultiIndex):
        if cols:
            pv.columns = [" | ".join(str(x) for x in tup if str(x)) for tup in pv.columns]
        else:
            pv.columns = [str(tup[0]) if len(tup) == 1 else " | ".join(map(str, tup)) for tup in pv.columns]
    pv.columns = [str(c) for c in pv.columns]
    pv.index.names = [str(x) for x in pv.index.names]
    if sort_by_total and margins and margins_name in pv.index:
        body = pv.drop(index=margins_name, errors="ignore")
        if len(body.columns):
            order = body.iloc[:, 0].sort_values(ascending=False).index
            pv = pd.concat([body.loc[order], pv.loc[[margins_name]]])
    pv = pv.reset_index()
    pv.columns = [str(c) for c in pv.columns]

    # 指标卡
    numeric_cols = [c for c in pv.columns if pd.api.types.is_numeric_dtype(pv[c])]
    metrics = []
    body = pv[pv.iloc[:, 0].astype(str) != margins_name] if margins else pv
    # 列维度存在时，一个值字段会展开成多个列（如 revenue | 线上、revenue | 线下）。
    # 指标和图表应按值字段汇总，而不是只取第一列。
    value_groups: dict[str, list[str]] = {}
    for value in values:
        members = [
            c for c in numeric_cols
            if c == value or c.startswith(f"{value} | ")
        ]
        if margins:
            members = [c for c in members if c.split(" | ")[-1] != margins_name]
        if members:
            value_groups[value] = members
    first_value = next(iter(value_groups), None)
    if first_value:
        members = value_groups[first_value]
        total = pv.loc[pv.iloc[:, 0].astype(str) == margins_name, members]
        if len(total) == 0:
            total_val = body[members].sum().sum() if agg == "sum" else body[members].mean().mean()
        else:
            total_val = total.iloc[0].sum()
        metrics = [
            {"label": "总记录数", "value": int(len(work))},
            {"label": f"{first_value} 合计/均值", "value": safe_float(total_val)},
            {"label": "分组行数", "value": int(len(body))},
        ]

    chart = {}
    if value_groups and len(body):
        top = body.head(20)
        series = []
        for value, members in value_groups.items():
            vals = top[members].sum(axis=1) if len(members) > 1 else top[members[0]]
            series.append({"name": value, "values": [to_jsonable(x) for x in vals.tolist()]})
        chart = {
            "type": "bar",
            "labels": [str(x) for x in top.iloc[:, 0].tolist()],
            "series": series,
            "title": f"{' / '.join(value_groups)} 按 {rows[0]}",
        }
    return {
        "rows": rows, "cols": cols, "values": values, "aggfunc": aggfunc,
        "agg_label": AGG_LABELS.get(aggfunc, aggfunc),
        "table": table(pv, name="数据透视"),
        "metrics": metrics,
        "chart": chart,
        "pivot_frame": pv,
    }


def pivot_for_export(result: dict) -> pd.DataFrame:
    return result.get("pivot_frame")
