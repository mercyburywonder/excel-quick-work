"""P1 语义层：指标字典、安全公式求值与 DAX/Excel 公式模板库。"""
from __future__ import annotations

import ast
import json
import math
import re
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd

from engine.store import WORKSPACE

METRICS_FILE = WORKSPACE / "metrics.json"
_LOCK_HELP = "指标公式只允许使用列名、数字与 sum/mean/min/max/count/nunique/median/std/var/ratio/round/abs。"

INDUSTRIES = {
    "sales": "商业销售",
    "medical": "医药临床",
    "internet": "互联网",
    "finance": "财务",
    "generic": "通用",
}

BUILTIN = [
    {"id": "total_sales", "name": "总销售额", "industry": "sales", "formula": "sum(revenue)",
     "unit": "¥", "format": "currency", "description": "订单收入合计", "owner": "数据团队"},
    {"id": "total_cost", "name": "总成本", "industry": "sales", "formula": "sum(cost)",
     "unit": "¥", "format": "currency", "description": "订单成本合计", "owner": "数据团队"},
    {"id": "gross_profit", "name": "毛利", "industry": "sales", "formula": "sum(revenue - cost)",
     "unit": "¥", "format": "currency", "description": "收入减成本", "owner": "数据团队"},
    {"id": "gross_margin", "name": "毛利率", "industry": "sales",
     "formula": "ratio(sum(revenue) - sum(cost), sum(revenue))",
     "unit": "%", "format": "percent", "description": "毛利 / 收入", "owner": "数据团队"},
    {"id": "order_count", "name": "订单数", "industry": "sales", "formula": "nunique(order_id)",
     "unit": "单", "format": "number", "description": "去重订单数", "owner": "数据团队"},
    {"id": "aov", "name": "客单价", "industry": "sales",
     "formula": "ratio(sum(revenue), nunique(order_id))",
     "unit": "¥", "format": "currency", "description": "收入 / 订单数", "owner": "数据团队"},
    {"id": "qty_total", "name": "销量", "industry": "sales", "formula": "sum(qty)",
     "unit": "件", "format": "number", "description": "销售数量合计", "owner": "数据团队"},
    {"id": "subject_count", "name": "受试者数", "industry": "medical", "formula": "nunique(subject_id)",
     "unit": "人", "format": "number", "description": "去重受试者数", "owner": "临床团队"},
    {"id": "avg_age", "name": "平均年龄", "industry": "medical", "formula": "mean(age)",
     "unit": "岁", "format": "number", "description": "受试者平均年龄", "owner": "临床团队"},
    {"id": "ae_rate", "name": "不良事件率", "industry": "medical",
     "formula": "ratio(sum(adverse_event), count(subject_id))",
     "unit": "%", "format": "percent", "description": "不良事件数 / 受试者数", "owner": "临床团队"},
    {"id": "impressions", "name": "曝光量", "industry": "internet", "formula": "sum(impressions)",
     "unit": "次", "format": "number", "description": "广告曝光合计", "owner": "增长团队"},
    {"id": "ctr", "name": "点击率", "industry": "internet",
     "formula": "ratio(sum(clicks), sum(impressions))",
     "unit": "%", "format": "percent", "description": "点击 / 曝光", "owner": "增长团队"},
    {"id": "conversion_rate", "name": "转化率", "industry": "internet",
     "formula": "ratio(sum(conversions), sum(clicks))",
     "unit": "%", "format": "percent", "description": "转化 / 点击", "owner": "增长团队"},
    {"id": "revenue", "name": "收入", "industry": "finance", "formula": "sum(revenue)",
     "unit": "¥", "format": "currency", "description": "财务收入合计", "owner": "财务团队"},
    {"id": "profit", "name": "利润", "industry": "finance", "formula": "sum(revenue - cost)",
     "unit": "¥", "format": "currency", "description": "收入减成本", "owner": "财务团队"},
    {"id": "profit_margin", "name": "利润率", "industry": "finance",
     "formula": "ratio(sum(revenue) - sum(cost), sum(revenue))",
     "unit": "%", "format": "percent", "description": "利润 / 收入", "owner": "财务团队"},
]

FORMULAS = [
    {"id": "dax_total", "name": "总销售额（DAX）", "kind": "dax",
     "formula": "SUM('销售明细'[revenue])", "description": "基础求和，度量名使用 ASCII。",
     "params": ["表名", "金额列"]},
    {"id": "dax_margin", "name": "毛利率（DAX）", "kind": "dax",
     "formula": "DIVIDE([GrossProfit], [TotalSales])", "description": "先定义毛利与销售额度量，再计算比率。",
     "params": ["毛利度量", "销售额度量"]},
    {"id": "dax_yoy", "name": "同比增长（DAX）", "kind": "dax",
     "formula": "VAR cy = [TotalSales]\nVAR py = CALCULATE([TotalSales], SAMEPERIODLASTYEAR('日期'[Date]))\nRETURN DIVIDE(cy - py, py)",
     "description": "需要日期表与关系；适合月度/年度同比。", "params": ["日期表", "日期列"]},
    {"id": "excel_margin", "name": "毛利率（Excel）", "kind": "excel",
     "formula": "=IFERROR((SUM(收入列)-SUM(成本列))/SUM(收入列),0)", "description": "适合 Excel 表格汇总行。",
     "params": ["收入列", "成本列"]},
    {"id": "excel_yoy", "name": "同比（Excel）", "kind": "excel",
     "formula": "=IFERROR(本期/去年同期-1,0)", "description": "把本期与去年同期放在相邻单元格。",
     "params": ["本期", "去年同期"]},
    {"id": "pandas_rolling", "name": "滚动 12 个月（Pandas）", "kind": "pandas",
     "formula": "df.sort_values('month').set_index('month')['revenue'].rolling(12).sum()",
     "description": "按月份排序后滚动求和。", "params": ["日期列", "金额列"]},
]


def _load_custom() -> list[dict]:
    if not METRICS_FILE.exists():
        return []
    try:
        data = json.loads(METRICS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write_custom(items: list[dict]) -> None:
    METRICS_FILE.parent.mkdir(parents=True, exist_ok=True)
    METRICS_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


def catalog() -> dict:
    custom = _load_custom()
    return {
        "industries": [{"id": k, "name": v} for k, v in INDUSTRIES.items()],
        "metrics": BUILTIN + custom,
        "builtin_count": len(BUILTIN),
        "custom_count": len(custom),
        "formulas": FORMULAS,
        "help": _LOCK_HELP,
    }


def list_metrics(industry: str | None = None) -> list[dict]:
    items = BUILTIN + _load_custom()
    if industry:
        items = [m for m in items if m.get("industry") == industry]
    return items


def _metric(metric_id: str) -> dict:
    for m in BUILTIN + _load_custom():
        if m.get("id") == metric_id:
            return m
    raise ValueError("指标不存在")


def save_metric(payload: dict) -> dict:
    name = str(payload.get("name") or "").strip()
    formula = str(payload.get("formula") or "").strip()
    if not name:
        raise ValueError("指标名称不能为空")
    if not formula:
        raise ValueError("指标公式不能为空")
    _validate_formula(formula)
    custom = _load_custom()
    metric_id = str(payload.get("id") or "").strip()
    builtin_ids = {m["id"] for m in BUILTIN}
    if metric_id and metric_id in builtin_ids:
        raise ValueError("内置指标不可覆盖，请换一个 id")
    if not metric_id:
        metric_id = "m_" + uuid.uuid4().hex[:8]
    item = {
        "id": metric_id,
        "name": name,
        "industry": payload.get("industry") or "generic",
        "formula": formula,
        "unit": str(payload.get("unit") or ""),
        "format": payload.get("format") or "number",
        "description": str(payload.get("description") or ""),
        "owner": str(payload.get("owner") or "本地用户"),
        "custom": True,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    out = [m for m in custom if m.get("id") != metric_id]
    out.append(item)
    _write_custom(out)
    return item


def delete_metric(metric_id: str) -> bool:
    if metric_id in {m["id"] for m in BUILTIN}:
        raise ValueError("内置指标不可删除")
    custom = _load_custom()
    kept = [m for m in custom if m.get("id") != metric_id]
    if len(kept) == len(custom):
        return False
    _write_custom(kept)
    return True


# ---------------------------------------------------------------- 安全求值
_ALLOWED_FUNCS = {"sum", "mean", "min", "max", "count", "nunique", "median", "std", "var",
                  "ratio", "round", "abs"}


def _validate_formula(formula: str) -> None:
    try:
        tree = ast.parse(formula, mode="eval")
    except SyntaxError as exc:
        raise ValueError(f"公式语法错误：{exc.msg}") from exc
    for node in ast.walk(tree):
        if isinstance(node, (ast.Attribute, ast.Subscript, ast.Lambda, ast.ListComp,
                             ast.DictComp, ast.SetComp, ast.GeneratorExp, ast.Import)):
            raise ValueError(_LOCK_HELP)
        if isinstance(node, ast.Call):
            if not isinstance(node.func, ast.Name) or node.func.id not in _ALLOWED_FUNCS:
                raise ValueError(_LOCK_HELP)
        if isinstance(node, ast.Name) and isinstance(node.ctx, ast.Load):
            if node.id in _ALLOWED_FUNCS or node.id in {"True", "False"}:
                continue
            # 列名在 evaluate 时校验；这里只阻止明显的内置危险名
            if node.id.startswith("__"):
                raise ValueError(_LOCK_HELP)


def _series(df: pd.DataFrame, name: str) -> pd.Series:
    if name not in df.columns:
        raise ValueError(f"缺少字段：{name}")
    return df[name]


def _eval(node: ast.AST, df: pd.DataFrame):
    if isinstance(node, ast.Expression):
        return _eval(node.body, df)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.Name):
        if node.id == "True":
            return 1.0
        if node.id == "False":
            return 0.0
        return _series(df, node.id)
    if isinstance(node, ast.UnaryOp):
        v = _eval(node.operand, df)
        if isinstance(node.op, ast.USub):
            return -v
        if isinstance(node.op, ast.UAdd):
            return +v
        raise ValueError("不支持的运算符")
    if isinstance(node, ast.BinOp):
        a, b = _eval(node.left, df), _eval(node.right, df)
        if isinstance(node.op, ast.Add):
            return a + b
        if isinstance(node.op, ast.Sub):
            return a - b
        if isinstance(node.op, ast.Mult):
            return a * b
        if isinstance(node.op, ast.Div):
            return a / b
        if isinstance(node.op, ast.Mod):
            return a % b
        if isinstance(node.op, ast.Pow):
            return a ** b
        raise ValueError("不支持的运算符")
    if isinstance(node, ast.Call):
        name = node.func.id
        args = [_eval(a, df) for a in node.args]
        if name == "sum":
            return float(pd.Series(args[0]).sum()) if args else float(len(df))
        if name == "mean":
            return float(pd.Series(args[0]).mean())
        if name == "min":
            return float(pd.Series(args[0]).min())
        if name == "max":
            return float(pd.Series(args[0]).max())
        if name == "count":
            return float(pd.Series(args[0]).count()) if args else float(len(df))
        if name == "nunique":
            return float(pd.Series(args[0]).nunique())
        if name == "median":
            return float(pd.Series(args[0]).median())
        if name == "std":
            return float(pd.Series(args[0]).std())
        if name == "var":
            return float(pd.Series(args[0]).var())
        if name == "ratio":
            if len(args) != 2:
                raise ValueError("ratio 需要两个参数")
            return args[0] / args[1] if args[1] else float("nan")
        if name == "round":
            return float(round(float(args[0]), int(args[1]) if len(args) > 1 else 2))
        if name == "abs":
            return abs(args[0])
    raise ValueError(_LOCK_HELP)


def evaluate(df: pd.DataFrame, metric: dict) -> dict:
    try:
        _validate_formula(metric["formula"])
        value = _eval(ast.parse(metric["formula"], mode="eval"), df)
        if isinstance(value, pd.Series):
            value = value.sum()
        value = float(value)
        if not math.isfinite(value):
            return {**metric, "value": None, "error": "结果为空或不是有限数"}
        return {**metric, "value": value}
    except Exception as exc:
        return {**metric, "value": None, "error": str(exc)}


def evaluate_all(df: pd.DataFrame, metric_ids: list[str] | None = None) -> list[dict]:
    items = list_metrics()
    if metric_ids:
        wanted = set(metric_ids)
        items = [m for m in items if m.get("id") in wanted]
    return [evaluate(df, m) for m in items]
