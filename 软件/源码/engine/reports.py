"""行业报表模板：把一张标准数据表快速组装成可下载的 Excel 报告。"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

from . import store
from .export import export_report
from .pivot import build_pivot
from .profile import profile as profile_df
from .utils import fmt_num, safe_name


TEMPLATES: list[dict[str, Any]] = [
    {
        "id": "sales",
        "name": "销售经营分析",
        "industry": "商业 / 零售",
        "desc": "销售额、毛利率、订单与区域/渠道结构，含趋势图。",
        "kpis": ["销售额", "毛利率", "订单数", "客单价"],
    },
    {
        "id": "medical",
        "name": "临床研究概览",
        "industry": "医药 / 临床",
        "desc": "受试者、年龄、不良事件与治疗组对比。",
        "kpis": ["受试者", "平均年龄", "不良事件率", "平均随访"],
    },
    {
        "id": "internet",
        "name": "互联网增长简报",
        "industry": "互联网 / 增长",
        "desc": "曝光、点击、转化、渠道结构与日趋势。",
        "kpis": ["曝光", "点击率", "转化率", "收入"],
    },
    {
        "id": "finance",
        "name": "财务经营摘要",
        "industry": "财务 / 通用",
        "desc": "收入、成本、利润与费用结构；字段不足时自动降级为通用摘要。",
        "kpis": ["收入", "成本", "利润", "利润率"],
    },
]


def catalog() -> dict[str, Any]:
    return {"templates": TEMPLATES}


def _pick(df: pd.DataFrame, *names: str) -> str | None:
    lower = {str(c).strip().lower(): str(c) for c in df.columns}
    for name in names:
        if name in df.columns:
            return name
        found = lower.get(name.strip().lower())
        if found:
            return found
    return None


def _num(df: pd.DataFrame, column: str | None) -> pd.Series:
    if not column or column not in df.columns:
        return pd.Series(dtype="float64")
    return pd.to_numeric(df[column], errors="coerce")


def _money(value: float) -> str:
    value = float(value or 0)
    if abs(value) >= 1e8:
        return f"¥{value / 1e8:.2f}亿"
    if abs(value) >= 1e4:
        return f"¥{value / 1e4:.1f}万"
    return f"¥{value:,.0f}"


def _pct(value: float) -> str:
    return f"{float(value or 0) * 100:.1f}%"


def _int(value: float) -> str:
    return f"{int(value or 0):,}"


def _bar(df: pd.DataFrame, group: str, value: str, title: str,
         agg: str = "sum", top: int = 12) -> dict[str, Any] | None:
    if group not in df.columns or value not in df.columns:
        return None
    work = df[[group, value]].copy()
    work[value] = pd.to_numeric(work[value], errors="coerce")
    work = work.dropna(subset=[group, value])
    if work.empty:
        return None
    if agg == "mean":
        out = work.groupby(group, dropna=False)[value].mean()
    elif agg == "count":
        out = work.groupby(group, dropna=False)[value].count()
    else:
        out = work.groupby(group, dropna=False)[value].sum()
    out = out.sort_values(ascending=False).head(top)
    return {
        "type": "bar",
        "title": title,
        "labels": [str(x) for x in out.index],
        "series": [{"name": value, "values": [float(x) for x in out.values]}],
    }


def _line_by_month(df: pd.DataFrame, date_col: str | None, value_col: str | None,
                   title: str) -> dict[str, Any] | None:
    if not date_col or not value_col or date_col not in df.columns or value_col not in df.columns:
        return None
    dates = pd.to_datetime(df[date_col], errors="coerce")
    values = pd.to_numeric(df[value_col], errors="coerce")
    work = pd.DataFrame({"date": dates, "value": values}).dropna()
    if work.empty:
        return None
    work["month"] = work["date"].dt.to_period("M").astype(str)
    out = work.groupby("month")["value"].sum().sort_index()
    return {
        "type": "line",
        "title": title,
        "labels": [str(x) for x in out.index],
        "series": [{"name": value_col, "values": [float(x) for x in out.values]}],
    }


def _doughnut(df: pd.DataFrame, group: str | None, value: str | None,
              title: str) -> dict[str, Any] | None:
    if not group or not value or group not in df.columns or value not in df.columns:
        return None
    work = df[[group, value]].copy()
    work[value] = pd.to_numeric(work[value], errors="coerce")
    work = work.dropna()
    if work.empty:
        return None
    out = work.groupby(group, dropna=False)[value].sum().sort_values(ascending=False).head(8)
    return {
        "type": "doughnut",
        "title": title,
        "labels": [str(x) for x in out.index],
        "series": [{"name": value, "values": [float(x) for x in out.values]}],
    }


def _sales(df: pd.DataFrame) -> dict[str, Any]:
    rev = _pick(df, "revenue", "销售额", "收入", "amount", "gmv")
    cost = _pick(df, "cost", "成本", "cost_amount")
    order = _pick(df, "order_id", "订单号", "订单编号", "order_no")
    region = _pick(df, "region", "区域", "地区", "province")
    channel = _pick(df, "channel", "渠道", "来源")
    date = _pick(df, "order_date", "date", "日期", "dt")
    revenue = _num(df, rev)
    total = float(revenue.sum()) if len(revenue) else 0.0
    orders = int(df[order].nunique()) if order else len(df)
    cost_total = float(_num(df, cost).sum()) if cost else 0.0
    margin = (total - cost_total) / total if total else 0.0
    kpis = [
        ("销售额", _money(total)),
        ("毛利率", _pct(margin)),
        ("订单数", _int(orders)),
        ("客单价", _money(total / orders if orders else 0)),
    ]
    charts = []
    if rev:
        bar = _bar(df, region, rev, "区域销售额") if region else None
        if bar:
            charts.append(bar)
        line = _line_by_month(df, date, rev, "月度销售额")
        if line:
            charts.append(line)
        dough = _doughnut(df, channel, rev, "渠道结构")
        if dough:
            charts.append(dough)
    notes = [f"销售模板：{orders:,} 笔订单，销售额 {_money(total)}，毛利率 {_pct(margin)}。"]
    return {"kpis": kpis, "rows": [region] if region else [], "cols": [channel] if channel else [],
            "values": [rev] if rev else [], "charts": charts, "notes": notes}


def _medical(df: pd.DataFrame) -> dict[str, Any]:
    subject = _pick(df, "patient_id", "subject_id", "受试者", "患者编号")
    age = _pick(df, "age", "年龄")
    ae = _pick(df, "adverse_event", "不良事件", "ae")
    treatment = _pick(df, "treatment", "治疗组", "组别", "arm")
    follow = _pick(df, "followup_days", "随访天数", "follow_up")
    subjects = int(df[subject].nunique()) if subject else len(df)
    ages = _num(df, age)
    ae_series = df[ae] if ae else pd.Series(dtype="object")
    if ae and len(ae_series):
        positive = ae_series.astype(str).str.strip().str.lower().isin(
            {"1", "true", "yes", "y", "是", "有", "发生"}
        )
        ae_rate = float(positive.mean())
    else:
        ae_rate = 0.0
    follow_mean = float(_num(df, follow).mean()) if follow else 0.0
    kpis = [
        ("受试者", _int(subjects)),
        ("平均年龄", f"{ages.mean():.1f}" if len(ages.dropna()) else "—"),
        ("不良事件率", _pct(ae_rate)),
        ("平均随访", f"{follow_mean:.0f} 天" if follow else "—"),
    ]
    charts = []
    if treatment and ae:
        grouped = df[[treatment, ae]].copy()
        grouped[ae] = grouped[ae].astype(str).str.strip().str.lower().isin(
            {"1", "true", "yes", "y", "是", "有", "发生"}
        )
        rate = grouped.groupby(treatment)[ae].mean().sort_values(ascending=False).head(12)
        charts.append({
            "type": "bar", "title": "各治疗组不良事件率",
            "labels": [str(x) for x in rate.index],
            "series": [{"name": "不良事件率", "values": [float(x) * 100 for x in rate.values]}],
        })
    notes = [f"临床模板：{subjects:,} 名受试者，不良事件率 {_pct(ae_rate)}。"]
    return {"kpis": kpis, "rows": [treatment] if treatment else [], "cols": [ae] if ae else [],
            "values": [subject] if subject else [], "charts": charts, "notes": notes}


def _internet(df: pd.DataFrame) -> dict[str, Any]:
    imp = _pick(df, "impressions", "曝光", "展现")
    clicks = _pick(df, "clicks", "点击")
    signups = _pick(df, "signups", "注册", "leads")
    activations = _pick(df, "activations", "激活")
    revenue = _pick(df, "revenue", "收入", "gmv")
    channel = _pick(df, "channel", "渠道", "来源")
    device = _pick(df, "device", "设备")
    date = _pick(df, "dt", "date", "日期")
    imp_n = float(_num(df, imp).sum()) if imp else 0.0
    click_n = float(_num(df, clicks).sum()) if clicks else 0.0
    sign_n = float(_num(df, signups).sum()) if signups else 0.0
    rev_n = float(_num(df, revenue).sum()) if revenue else 0.0
    kpis = [
        ("曝光", _int(imp_n)),
        ("点击率", _pct(click_n / imp_n) if imp_n else "—"),
        ("转化率", _pct(sign_n / click_n) if click_n else "—"),
        ("收入", _money(rev_n) if revenue else "—"),
    ]
    charts = []
    if channel and clicks:
        bar = _bar(df, channel, clicks, "渠道点击量", top=10)
        if bar:
            charts.append(bar)
    if date and imp:
        line = _line_by_month(df, date, imp, "月度曝光趋势")
        if line:
            charts.append(line)
    if channel and revenue:
        dough = _doughnut(df, channel, revenue, "渠道收入结构")
        if dough:
            charts.append(dough)
    notes = [f"增长模板：曝光 {_int(imp_n)}，点击率 {_pct(click_n / imp_n) if imp_n else '—'}，转化率 {_pct(sign_n / click_n) if click_n else '—'}。"]
    return {"kpis": kpis, "rows": [channel] if channel else [], "cols": [device] if device else [],
            "values": [clicks] if clicks else [], "charts": charts, "notes": notes}


def _finance(df: pd.DataFrame) -> dict[str, Any]:
    rev = _pick(df, "revenue", "收入", "营业额", "amount")
    cost = _pick(df, "cost", "成本", "cost_amount")
    expense = _pick(df, "expense", "费用", "expenses")
    account = _pick(df, "account", "科目", "account_name")
    revenue = float(_num(df, rev).sum()) if rev else 0.0
    cost_n = float(_num(df, cost).sum()) if cost else 0.0
    expense_n = float(_num(df, expense).sum()) if expense else 0.0
    profit = revenue - cost_n - expense_n
    margin = profit / revenue if revenue else 0.0
    kpis = [
        ("收入", _money(revenue)),
        ("成本", _money(cost_n)),
        ("利润", _money(profit)),
        ("利润率", _pct(margin)),
    ]
    charts = []
    if account and rev:
        bar = _bar(df, account, rev, "科目收入", top=12)
        if bar:
            charts.append(bar)
    notes = [f"财务模板：收入 {_money(revenue)}，利润 {_money(profit)}，利润率 {_pct(margin)}。"]
    return {"kpis": kpis, "rows": [account] if account else [], "cols": [], "values": [rev] if rev else [],
            "charts": charts, "notes": notes}


_BUILDERS = {"sales": _sales, "medical": _medical, "internet": _internet, "finance": _finance}


def _generic(df: pd.DataFrame, meta: dict[str, Any]) -> dict[str, Any]:
    prof = profile_df(df)
    kpis = [
        ("数据行数", f"{len(df):,}"),
        ("字段数", str(df.shape[1])),
        ("质量评分", str(prof.get("quality_score", prof.get("score", "—")))),
        ("质量等级", str(prof.get("grade", "—"))),
    ]
    return {"kpis": kpis, "rows": [], "cols": [], "values": [], "charts": [],
            "notes": ["通用模板：数据未匹配到行业字段，已生成体检与预览报告。"]}


def build_report(dataset_id: str, template_id: str = "sales",
                 title: str | None = None, theme: dict | None = None) -> dict[str, Any]:
    template = next((x for x in TEMPLATES if x["id"] == template_id), None)
    if not template:
        raise ValueError("未知的报表模板")
    df, meta = store.load_dataset(dataset_id)
    if df is None or df.empty:
        raise ValueError("数据集为空")
    if template_id in _BUILDERS:
        spec = _BUILDERS[template_id](df)
    else:
        spec = _generic(df, meta)
    report_title = title or template["name"]
    pivot = None
    rows = [c for c in spec.get("rows", []) if c]
    cols = [c for c in spec.get("cols", []) if c]
    values = [c for c in spec.get("values", []) if c]
    if rows and values:
        try:
            pivot = build_pivot(
                df, rows=rows, cols=cols, values=values,
                aggfunc="count" if template_id == "medical" else "sum",
                fill_value=0, margins=True, margins_name="总计",
            )
            pivot["title"] = template["name"] + " · 数据透视"
        except Exception:
            pivot = None
    out_dir = store.WORKSPACE / "exports"
    out_dir.mkdir(parents=True, exist_ok=True)
    filename = f"template_{safe_name(template_id)}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    path = out_dir / filename
    export_report(
        path,
        title=report_title,
        dataset_name=meta.get("name") or "数据集",
        profile=profile_df(df),
        preview=df,
        pivot=pivot,
        charts=spec.get("charts", []),
        notes=spec.get("notes", []),
        theme=theme,
        kpis=spec.get("kpis", []),
    )
    return {
        "filename": filename,
        "download_url": f"/api/download/{filename}",
        "size": path.stat().st_size,
        "template_id": template_id,
        "title": report_title,
        "kpis": spec.get("kpis", []),
        "charts": len(spec.get("charts", [])),
        "notes": spec.get("notes", []),
    }
