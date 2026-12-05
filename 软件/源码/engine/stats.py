"""统计分析工具库。

所有方法返回统一结构：method / label / metrics / tables / interpretation / chart。
前端按 tables 渲染，图表由 charts.py 消费 chart spec。
"""
from __future__ import annotations

import math
from typing import Any

import numpy as np
import pandas as pd
from scipy import stats as st

from .utils import (fmt_num, fmt_p, numeric_columns, p_text, safe_float, stars,
                    table, to_jsonable)

# ------------------------------------------------------------------ 方法目录
STATS_METHODS: list[dict] = [
    {
        "id": "descriptive", "group": "描述与分布", "label": "描述统计",
        "desc": "均值、标准差、分位数、偏度、峰度与 95% 置信区间。",
        "params": [{"key": "columns", "type": "columns", "label": "数值列", "required": True,
                    "hint": "留空则分析全部数值列"}],
    },
    {
        "id": "normality", "group": "描述与分布", "label": "正态性检验",
        "desc": "Shapiro-Wilk / D'Agostino 检验，可按组分别判断。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "分组列（可选）"}],
    },
    {
        "id": "variance", "group": "描述与分布", "label": "方差齐性检验",
        "desc": "Levene 与 Bartlett 检验，判断 ANOVA/t 检验前提。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "分组列", "required": True}],
    },
    {
        "id": "t_one", "group": "均值检验", "label": "单样本 t 检验",
        "desc": "样本均值是否显著不同于给定参考值。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "mu", "type": "number", "label": "参考均值", "default": 0, "required": True}],
    },
    {
        "id": "t_two", "group": "均值检验", "label": "两独立样本 t 检验",
        "desc": "Welch t 检验（不要求方差齐），同时给出 Student t 结果。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "二分类分组列", "required": True}],
    },
    {
        "id": "t_paired", "group": "均值检验", "label": "配对样本 t 检验",
        "desc": "同一对象两次测量的均值差异，如治疗前后。",
        "params": [{"key": "col1", "type": "column", "label": "第一次测量", "required": True},
                   {"key": "col2", "type": "column", "label": "第二次测量", "required": True}],
    },
    {
        "id": "anova", "group": "均值检验", "label": "单因素方差分析",
        "desc": "三组及以上均值比较，附效应量 η² 与 Tukey HSD 两两比较。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "分组列", "required": True}],
    },
    {
        "id": "mannwhitney", "group": "非参数检验", "label": "Mann-Whitney U",
        "desc": "两组独立样本的秩和检验，不要求正态分布。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "二分类分组列", "required": True}],
    },
    {
        "id": "wilcoxon", "group": "非参数检验", "label": "Wilcoxon 符号秩",
        "desc": "配对样本的非参数检验。",
        "params": [{"key": "col1", "type": "column", "label": "第一次测量", "required": True},
                   {"key": "col2", "type": "column", "label": "第二次测量", "required": True}],
    },
    {
        "id": "kruskal", "group": "非参数检验", "label": "Kruskal-Wallis",
        "desc": "三组及以上独立样本的非参数检验。",
        "params": [{"key": "column", "type": "column", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "分组列", "required": True}],
    },
    {
        "id": "chi_square", "group": "分类数据", "label": "卡方独立性检验",
        "desc": "两个分类变量的关联性，附 Cramér's V；2×2 时补 Fisher 精确检验。",
        "params": [{"key": "row", "type": "column", "label": "行变量", "required": True},
                   {"key": "col", "type": "column", "label": "列变量", "required": True}],
    },
    {
        "id": "fisher", "group": "分类数据", "label": "Fisher 精确检验",
        "desc": "2×2 列联表的精确检验，适合小样本。",
        "params": [{"key": "row", "type": "column", "label": "行变量（二分）", "required": True},
                   {"key": "col", "type": "column", "label": "列变量（二分）", "required": True}],
    },
    {
        "id": "correlation", "group": "相关与回归", "label": "相关分析",
        "desc": "Pearson / Spearman 相关矩阵、p 值与强相关对。",
        "params": [{"key": "columns", "type": "columns", "label": "数值列", "required": True},
                   {"key": "method", "type": "select", "label": "相关方法", "default": "pearson",
                    "options": [{"value": "pearson", "label": "Pearson"}, {"value": "spearman", "label": "Spearman"}]}],
    },
    {
        "id": "regression", "group": "相关与回归", "label": "多元线性回归",
        "desc": "OLS 系数、标准误、t 检验、R²、调整 R²、VIF 与残差诊断。",
        "params": [{"key": "y", "type": "column", "label": "因变量 Y", "required": True},
                   {"key": "xs", "type": "columns", "label": "自变量 X", "required": True}],
    },
    {
        "id": "logistic", "group": "相关与回归", "label": "逻辑回归",
        "desc": "二分类因变量，输出系数、OR、AUC、准确率与混淆矩阵。",
        "params": [{"key": "y", "type": "column", "label": "因变量 Y（二分类）", "required": True},
                   {"key": "xs", "type": "columns", "label": "自变量 X", "required": True}],
    },
    {
        "id": "pca", "group": "降维与聚类", "label": "主成分分析 PCA",
        "desc": "标准化后降维，查看解释方差、载荷与 PC1/PC2 分布。",
        "params": [{"key": "columns", "type": "columns", "label": "数值列", "required": True},
                   {"key": "group", "type": "column", "label": "着色分组（可选）"}],
    },
    {
        "id": "kmeans", "group": "降维与聚类", "label": "K-Means 聚类",
        "desc": "标准化后聚类，输出轮廓系数、簇规模与簇中心。",
        "params": [{"key": "columns", "type": "columns", "label": "数值列", "required": True},
                   {"key": "k", "type": "number", "label": "簇数 K", "default": 3, "required": True},
                   {"key": "group", "type": "column", "label": "标签列（可选）"}],
    },
    {
        "id": "timeseries", "group": "时间序列", "label": "趋势与预测",
        "desc": "按日/周/月聚合，移动平均、线性趋势、季节项与向前预测。",
        "params": [{"key": "date", "type": "column", "label": "日期列", "required": True},
                   {"key": "value", "type": "column", "label": "数值列", "required": True},
                   {"key": "freq", "type": "select", "label": "聚合频率", "default": "D",
                    "options": [{"value": "D", "label": "日"}, {"value": "W", "label": "周"},
                                {"value": "ME", "label": "月"}, {"value": "QE", "label": "季度"}]},
                   {"key": "agg", "type": "select", "label": "聚合方式", "default": "sum",
                    "options": [{"value": "sum", "label": "求和"}, {"value": "mean", "label": "平均"}]},
                   {"key": "periods", "type": "number", "label": "预测期数", "default": 7}],
    },
    {
        "id": "survival", "group": "生存与 A/B", "label": "Kaplan-Meier 生存分析",
        "desc": "生存曲线、中位生存期与 log-rank 组间检验。",
        "params": [{"key": "time", "type": "column", "label": "随访时间", "required": True},
                   {"key": "event", "type": "column", "label": "事件发生（1/0）", "required": True},
                   {"key": "group", "type": "column", "label": "分组列（可选）"}],
    },
    {
        "id": "ab_test", "group": "生存与 A/B", "label": "A/B 实验检验",
        "desc": "两比例 z 检验、置信区间、相对提升与统计功效。",
        "params": [{"key": "group", "type": "column", "label": "实验分组列", "required": True},
                   {"key": "success", "type": "column", "label": "转化标记列（1/0）", "required": True},
                   {"key": "alpha", "type": "number", "label": "显著性水平", "default": 0.05}],
    },
    {
        "id": "sample_size", "group": "生存与 A/B", "label": "样本量 / 功效",
        "desc": "两比例实验所需样本量，或给定样本量下的检验功效。",
        "params": [{"key": "baseline", "type": "number", "label": "基线转化率", "default": 0.1, "required": True},
                   {"key": "mde", "type": "number", "label": "相对提升 MDE（如 0.1=10%）", "default": 0.1, "required": True},
                   {"key": "alpha", "type": "number", "label": "显著性水平", "default": 0.05},
                   {"key": "power", "type": "number", "label": "目标功效", "default": 0.8}],
    },
]

METHOD_MAP = {m["id"]: m for m in STATS_METHODS}
GROUP_ORDER = ["描述与分布", "均值检验", "非参数检验", "分类数据", "相关与回归", "降维与聚类", "时间序列", "生存与 A/B"]


def methods_catalog() -> dict:
    return {"groups": GROUP_ORDER, "methods": STATS_METHODS}


def _result(method: str, metrics: list[dict], tables: list[dict], interpretation: str,
            chart: dict | None = None, **extra) -> dict:
    meta = METHOD_MAP.get(method, {})
    out = {
        "method": method, "label": meta.get("label", method),
        "metrics": metrics, "tables": tables, "interpretation": interpretation,
        "chart": chart or {},
    }
    out.update(extra)
    return out


def _metric(label: str, value: Any, unit: str = "") -> dict:
    if isinstance(value, float):
        value = safe_float(value)
    return {"label": label, "value": to_jsonable(value), "unit": unit}


def _num_series(df: pd.DataFrame, col: str) -> pd.Series:
    return pd.to_numeric(df[col], errors="coerce")


def _clean_pairs(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    work = df[cols].copy()
    for c in cols:
        work[c] = pd.to_numeric(work[c], errors="coerce")
    return work.dropna()


def _groups(df: pd.DataFrame, value: str, group: str, min_n: int = 2) -> dict[str, pd.Series]:
    work = df[[value, group]].copy()
    work[value] = pd.to_numeric(work[value], errors="coerce")
    work = work.dropna()
    out = {}
    for name, g in work.groupby(group, observed=True):
        if len(g) >= min_n:
            out[str(name)] = g[value]
    if len(out) < 2:
        raise ValueError("分组后有效组不足 2 组（每组至少 2 条）")
    return out


# ------------------------------------------------------------------ 描述与分布
def descriptive(df: pd.DataFrame, p: dict) -> dict:
    cols = [c for c in (p.get("columns") or numeric_columns(df)) if c in df.columns]
    cols = [c for c in cols if pd.to_numeric(df[c], errors="coerce").notna().any()]
    if not cols:
        raise ValueError("没有可分析的数值列")
    rows = []
    for c in cols:
        s = _num_series(df, c).dropna()
        n = len(s)
        if n == 0:
            continue
        mean, sd = s.mean(), s.std()
        se = sd / math.sqrt(n) if n > 1 else 0
        ci = (mean - 1.96 * se, mean + 1.96 * se)
        rows.append([
            c, n, int(df[c].isna().sum()), mean, sd, s.min(), s.quantile(0.25),
            s.median(), s.quantile(0.75), s.max(), sd / mean * 100 if mean else None,
            s.skew(), s.kurtosis(), ci[0], ci[1],
        ])
    cols_tbl = ["字段", "有效 N", "缺失", "均值", "标准差", "最小值", "Q1", "中位数",
                "Q3", "最大值", "变异系数%", "偏度", "峰度", "95%CI下限", "95%CI上限"]
    tbl = table(pd.DataFrame(rows, columns=cols_tbl), name="描述统计")
    first = cols[0]
    chart = {"type": "histogram", "x": first, "title": f"{first} 分布"}
    return _result("descriptive", [
        _metric("分析字段", len(rows)), _metric("总样本量", len(df)),
        _metric("平均缺失率", round(df[cols].isna().mean().mean() * 100, 2), "%"),
    ], [tbl], f"共分析 {len(rows)} 个数值字段、{len(df)} 行。均值与中位数差距大、偏度绝对值 >1 时，分布可能明显偏斜，优先看中位数与四分位距。", chart)


def normality(df: pd.DataFrame, p: dict) -> dict:
    col = p.get("column")
    if not col or col not in df.columns:
        raise ValueError("请选择数值列")
    group = p.get("group")
    groups = {}
    if group and group in df.columns:
        for name, g in df.groupby(group, observed=True):
            s = pd.to_numeric(g[col], errors="coerce").dropna()
            if len(s) >= 3:
                groups[str(name)] = s
    else:
        s = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(s) >= 3:
            groups["全部"] = s
    if not groups:
        raise ValueError("有效样本不足（至少 3 条）")
    rows, conclusions = [], []
    for name, s in groups.items():
        n = len(s)
        if n <= 5000:
            stat, pv = st.shapiro(s)
            test = "Shapiro-Wilk"
        else:
            stat, pv = st.normaltest(s)
            test = "D'Agostino K²"
        rows.append([name, n, test, stat, pv, s.skew(), s.kurtosis(),
                     "不拒绝正态" if pv >= 0.05 else "拒绝正态"])
        conclusions.append(f"{name}：{p_text(pv)}")
    tbl = table(pd.DataFrame(rows, columns=["组别", "N", "检验", "统计量", "p 值", "偏度", "峰度", "结论"]),
                name="正态性检验")
    return _result("normality", [
        _metric("检验组数", len(groups)), _metric("总样本量", sum(len(s) for s in groups.values())),
    ], [tbl], "；".join(conclusions) + "。样本量很大时，轻微偏离也会显著，需结合 QQ 图/偏度判断。",
                    {"type": "histogram", "x": col, "title": f"{col} 分布"})


def variance(df: pd.DataFrame, p: dict) -> dict:
    col, group = p.get("column"), p.get("group")
    if not col or not group:
        raise ValueError("请选择数值列与分组列")
    gs = _groups(df, col, group, min_n=3)
    vals = list(gs.values())
    lev_stat, lev_p = st.levene(*vals, center="median")
    try:
        bar_stat, bar_p = st.bartlett(*vals)
    except Exception:
        bar_stat, bar_p = None, None
    rows = [["Levene（中位数中心）", lev_stat, lev_p, "方差齐" if lev_p >= 0.05 else "方差不齐"]]
    if bar_p is not None:
        rows.append(["Bartlett", bar_stat, bar_p, "方差齐" if bar_p >= 0.05 else "方差不齐"])
    tbl = table(pd.DataFrame(rows, columns=["检验", "统计量", "p 值", "结论"]), name="方差齐性")
    return _result("variance", [
        _metric("组数", len(gs)), _metric("Levene p", lev_p),
    ], [tbl], f"Levene {p_text(lev_p)}。若方差不齐，两组均值比较优先 Welch t 检验，多组用 Welch ANOVA 或非参数检验。",
                    {"type": "box", "x": group, "y": col, "title": f"{col} 分组箱线图"})


# ------------------------------------------------------------------ 均值检验
def t_one(df: pd.DataFrame, p: dict) -> dict:
    col = p.get("column")
    mu = float(p.get("mu", 0))
    s = _num_series(df, col).dropna()
    if len(s) < 2:
        raise ValueError("有效样本不足")
    t, pv = st.ttest_1samp(s, mu)
    diff = s.mean() - mu
    se = s.std() / math.sqrt(len(s))
    ci = st.t.interval(0.95, len(s) - 1, loc=diff, scale=se)
    d = diff / s.std() if s.std() else None
    tbl = table(pd.DataFrame([
        ["样本均值", s.mean()], ["参考值", mu], ["差值", diff], ["95%CI", f"[{ci[0]:.4g}, {ci[1]:.4g}]"],
        ["t 统计量", t], ["p 值", pv], ["Cohen's d", d],
    ], columns=["指标", "数值"]), name="单样本 t 检验")
    return _result("t_one", [
        _metric("样本均值", s.mean()), _metric("差值", diff), _metric("p 值", pv),
        _metric("Cohen's d", d),
    ], [tbl], f"样本均值 {fmt_num(s.mean())} 与参考值 {fmt_num(mu)} 相比，{p_text(pv)}。", 
                    {"type": "histogram", "x": col, "title": f"{col} 分布（参考值 {mu}）"})


def _two_group(df: pd.DataFrame, p: dict) -> tuple[str, str, pd.Series, pd.Series]:
    col, group = p.get("column"), p.get("group")
    if not col or not group:
        raise ValueError("请选择数值列与分组列")
    gs = _groups(df, col, group)
    names = list(gs)
    g1, g2 = p.get("group1"), p.get("group2")
    if g1 in gs and g2 in gs and g1 != g2:
        return g1, g2, gs[g1], gs[g2]
    return names[0], names[1], gs[names[0]], gs[names[1]]


def t_two(df: pd.DataFrame, p: dict) -> dict:
    n1, n2, a, b = _two_group(df, p)
    welch = st.ttest_ind(a, b, equal_var=False)
    student = st.ttest_ind(a, b, equal_var=True)
    diff = a.mean() - b.mean()
    se = math.sqrt(a.var(ddof=1) / len(a) + b.var(ddof=1) / len(b))
    ci = (diff - 1.96 * se, diff + 1.96 * se)
    sp = math.sqrt(((len(a) - 1) * a.var(ddof=1) + (len(b) - 1) * b.var(ddof=1)) / (len(a) + len(b) - 2))
    d = diff / sp if sp else None
    rows = [
        [n1, len(a), a.mean(), a.std(), a.median()],
        [n2, len(b), b.mean(), b.std(), b.median()],
    ]
    desc = table(pd.DataFrame(rows, columns=["组别", "N", "均值", "标准差", "中位数"]), name="分组描述")
    tests = table(pd.DataFrame([
        ["Welch t", welch.statistic, welch.pvalue, "推荐（不要求方差齐）"],
        ["Student t", student.statistic, student.pvalue, "方差齐时使用"],
    ], columns=["检验", "t", "p 值", "说明"]), name="t 检验")
    return _result("t_two", [
        _metric("均值差", diff), _metric("95%CI", f"[{ci[0]:.4g}, {ci[1]:.4g}]"),
        _metric("Cohen's d", d), _metric("Welch p", welch.pvalue),
    ], [desc, tests], f"{n1} 均值 {fmt_num(a.mean())}，{n2} 均值 {fmt_num(b.mean())}，差值 {fmt_num(diff)}；Welch 检验 {p_text(welch.pvalue)}。",
                    {"type": "box", "x": p.get("group"), "y": p.get("column"),
                     "title": f"{p.get('column')} 分组箱线图"})


def t_paired(df: pd.DataFrame, p: dict) -> dict:
    c1, c2 = p.get("col1"), p.get("col2")
    work = _clean_pairs(df, [c1, c2])
    if len(work) < 3:
        raise ValueError("配对样本不足（至少 3 对）")
    a, b = work[c1], work[c2]
    t, pv = st.ttest_rel(a, b)
    diff = a - b
    se = diff.std() / math.sqrt(len(diff))
    ci = st.t.interval(0.95, len(diff) - 1, loc=diff.mean(), scale=se)
    tbl = table(pd.DataFrame([
        ["配对 N", len(work)], ["前测均值", a.mean()], ["后测均值", b.mean()],
        ["差值均值", diff.mean()], ["差值标准差", diff.std()],
        ["95%CI", f"[{ci[0]:.4g}, {ci[1]:.4g}]"], ["t", t], ["p 值", pv],
    ], columns=["指标", "数值"]), name="配对 t 检验")
    return _result("t_paired", [
        _metric("差值均值", diff.mean()), _metric("p 值", pv),
    ], [tbl], f"两次测量差值均值 {fmt_num(diff.mean())}，{p_text(pv)}。",
                    {"type": "histogram", "values": [safe_float(x) for x in diff.tolist()],
                     "title": "配对差值分布"})


def anova(df: pd.DataFrame, p: dict) -> dict:
    col, group = p.get("column"), p.get("group")
    gs = _groups(df, col, group, min_n=2)
    vals = list(gs.values())
    f, pv = st.f_oneway(*vals)
    allv = np.concatenate([v.values for v in vals])
    ss_between = sum(len(v) * (v.mean() - allv.mean()) ** 2 for v in vals)
    ss_total = ((allv - allv.mean()) ** 2).sum()
    eta2 = ss_between / ss_total if ss_total else None
    rows = [[name, len(v), v.mean(), v.std(), v.median()] for name, v in gs.items()]
    desc = table(pd.DataFrame(rows, columns=["组别", "N", "均值", "标准差", "中位数"]), name="分组描述")
    tables = [desc, table(pd.DataFrame([["组间", ss_between, len(gs) - 1, ss_between / (len(gs) - 1)],
                                        ["组内", ss_total - ss_between, len(allv) - len(gs),
                                         (ss_total - ss_between) / (len(allv) - len(gs))],
                                        ["总计", ss_total, len(allv) - 1, None]],
                                       columns=["来源", "平方和", "df", "均方"]), name="方差分析表")]
    tukey_text = ""
    try:
        if hasattr(st, "tukey_hsd") and len(gs) >= 3:
            res = st.tukey_hsd(*vals)
            names = list(gs)
            rows = []
            for i in range(len(names)):
                for j in range(i + 1, len(names)):
                    rows.append([f"{names[i]} vs {names[j]}", res.statistic[i, j], res.pvalue[i, j],
                                 "显著" if res.pvalue[i, j] < 0.05 else "不显著"])
            tables.append(table(pd.DataFrame(rows, columns=["比较", "统计量", "p 值", "结论"]), name="Tukey HSD"))
            sig = [r for r in rows if r[3] == "显著"]
            tukey_text = f" Tukey HSD 显示 {len(sig)} 对组间差异显著。" if sig else " Tukey HSD 未发现显著的两两差异。"
    except Exception:
        pass
    return _result("anova", [
        _metric("F", f), _metric("p 值", pv), _metric("η²", eta2), _metric("组数", len(gs)),
    ], tables, f"F = {fmt_num(f)}，{p_text(pv)}；组别解释了 {fmt_num((eta2 or 0) * 100)}% 的总变异。{tukey_text}",
                    {"type": "box", "x": group, "y": col, "title": f"{col} 分组箱线图"})


# ------------------------------------------------------------------ 非参数
def mannwhitney(df: pd.DataFrame, p: dict) -> dict:
    n1, n2, a, b = _two_group(df, p)
    res = st.mannwhitneyu(a, b, alternative="two-sided")
    # 秩相关效应量
    u = res.statistic
    r = 1 - (2 * u) / (len(a) * len(b)) if len(a) * len(b) else None
    tbl = table(pd.DataFrame([
        [n1, len(a), a.median(), a.mean()], [n2, len(b), b.median(), b.mean()],
    ], columns=["组别", "N", "中位数", "均值"]), name="分组描述")
    return _result("mannwhitney", [
        _metric("U", u), _metric("p 值", res.pvalue), _metric("秩效应 r", r),
    ], [tbl], f"{n1} 中位数 {fmt_num(a.median())}，{n2} 中位数 {fmt_num(b.median())}；{p_text(res.pvalue)}。",
                    {"type": "box", "x": p.get("group"), "y": p.get("column"), "title": "分组箱线图"})


def wilcoxon(df: pd.DataFrame, p: dict) -> dict:
    c1, c2 = p.get("col1"), p.get("col2")
    work = _clean_pairs(df, [c1, c2])
    if len(work) < 5:
        raise ValueError("有效配对不足（至少 5 对）")
    res = st.wilcoxon(work[c1], work[c2])
    diff = work[c1] - work[c2]
    return _result("wilcoxon", [
        _metric("配对 N", len(work)), _metric("差值中位数", diff.median()),
        _metric("统计量", res.statistic), _metric("p 值", res.pvalue),
    ], [table(pd.DataFrame([["前测中位数", work[c1].median()], ["后测中位数", work[c2].median()],
                            ["差值中位数", diff.median()], ["p 值", res.pvalue]],
                           columns=["指标", "数值"]), name="Wilcoxon")],
                    f"配对差值中位数 {fmt_num(diff.median())}，{p_text(res.pvalue)}。",
                    {"type": "histogram", "values": [safe_float(x) for x in diff.tolist()],
                     "title": "配对差值分布"})


def kruskal(df: pd.DataFrame, p: dict) -> dict:
    col, group = p.get("column"), p.get("group")
    gs = _groups(df, col, group, min_n=2)
    res = st.kruskal(*list(gs.values()))
    rows = [[k, len(v), v.median(), v.mean()] for k, v in gs.items()]
    return _result("kruskal", [
        _metric("H", res.statistic), _metric("p 值", res.pvalue), _metric("组数", len(gs)),
    ], [table(pd.DataFrame(rows, columns=["组别", "N", "中位数", "均值"]), name="分组描述")],
                    f"Kruskal-Wallis H = {fmt_num(res.statistic)}，{p_text(res.pvalue)}。",
                    {"type": "box", "x": group, "y": col, "title": "分组箱线图"})


# ------------------------------------------------------------------ 分类数据
def chi_square(df: pd.DataFrame, p: dict) -> dict:
    r, c = p.get("row"), p.get("col")
    work = df[[r, c]].dropna()
    if len(work) < 5:
        raise ValueError("有效样本不足")
    ct = pd.crosstab(work[r], work[c])
    if ct.shape[0] < 2 or ct.shape[1] < 2:
        raise ValueError("两个变量都至少需要 2 个类别")
    chi2, pv, dof, expected = st.chi2_contingency(ct)
    n = ct.values.sum()
    cramers = math.sqrt(chi2 / (n * (min(ct.shape) - 1))) if n else None
    tables = [table(ct, index=True, name="观察频数")]
    exp_df = pd.DataFrame(expected, index=ct.index, columns=ct.columns).round(2)
    tables.append(table(exp_df, index=True, name="期望频数"))
    extra = ""
    if ct.shape == (2, 2):
        odds, fp = st.fisher_exact(ct.values)
        extra = f" 2×2 表 Fisher 精确检验 p = {fmt_p(fp)}，OR = {fmt_num(odds)}。"
    return _result("chi_square", [
        _metric("χ²", chi2), _metric("p 值", pv), _metric("自由度", dof),
        _metric("Cramér's V", cramers),
    ], tables, f"χ² = {fmt_num(chi2)}，{p_text(pv)}；关联强度 Cramér's V = {fmt_num(cramers)}（0~1，越大越强）。{extra}",
                    {"type": "bar", "labels": [str(i) for i in ct.index],
                     "series": [{"name": str(c), "values": [int(x) for x in ct[c].tolist()]} for c in ct.columns],
                     "title": f"{r} × {c} 分布"})


def fisher(df: pd.DataFrame, p: dict) -> dict:
    r, c = p.get("row"), p.get("col")
    work = df[[r, c]].dropna()
    ct = pd.crosstab(work[r], work[c])
    if ct.shape != (2, 2):
        raise ValueError("Fisher 精确检验要求 2×2 列联表")
    odds, pv = st.fisher_exact(ct.values)
    return _result("fisher", [
        _metric("OR", odds), _metric("p 值", pv), _metric("N", int(ct.values.sum())),
    ], [table(ct, index=True, name="2×2 列联表")],
                    f"OR = {fmt_num(odds)}，{p_text(pv)}。",
                    {"type": "bar", "labels": [str(i) for i in ct.index],
                     "series": [{"name": str(c), "values": [int(x) for x in ct[c].tolist()]} for c in ct.columns],
                     "title": "2×2 分布"})


# ------------------------------------------------------------------ 相关与回归
def correlation(df: pd.DataFrame, p: dict) -> dict:
    cols = [c for c in (p.get("columns") or numeric_columns(df)) if c in df.columns]
    cols = [c for c in cols if pd.to_numeric(df[c], errors="coerce").notna().sum() >= 3]
    if len(cols) < 2:
        raise ValueError("至少选择 2 个有效数值列")
    work = _clean_pairs(df, cols)
    method = p.get("method", "pearson")
    if method == "spearman":
        corr = work.corr(method="spearman")
        pmat = pd.DataFrame(np.ones_like(corr), index=corr.index, columns=corr.columns)
        for i, a in enumerate(cols):
            for j, b in enumerate(cols):
                if i < j:
                    rho, pv = st.spearmanr(work[a], work[b])
                    pmat.iloc[i, j] = pmat.iloc[j, i] = pv
    else:
        corr = work.corr(method="pearson")
        pmat = pd.DataFrame(np.ones_like(corr), index=corr.index, columns=corr.columns)
        for i, a in enumerate(cols):
            for j, b in enumerate(cols):
                if i < j:
                    r, pv = st.pearsonr(work[a], work[b])
                    pmat.iloc[i, j] = pmat.iloc[j, i] = pv
    pairs = []
    for i, a in enumerate(cols):
        for j in range(i + 1, len(cols)):
            b = cols[j]
            r = corr.iloc[i, j]
            pairs.append([a, b, r, pmat.iloc[i, j], stars(pmat.iloc[i, j])])
    pairs.sort(key=lambda x: abs(x[2]) if pd.notna(x[2]) else 0, reverse=True)
    pair_tbl = table(pd.DataFrame(pairs, columns=["变量 A", "变量 B", "相关系数", "p 值", "显著性"]),
                     name="相关对（按强度排序）")
    return _result("correlation", [
        _metric("变量数", len(cols)), _metric("有效样本", len(work)),
        _metric("最强相关", pairs[0][2] if pairs else None),
    ], [table(corr.round(4), index=True, name="相关矩阵"),
        table(pmat.round(4), index=True, name="p 值矩阵"), pair_tbl],
                    f"共 {len(cols)} 个变量、{len(work)} 条完整样本。最强相关为 {pairs[0][0]} 与 {pairs[0][1]}（r = {fmt_num(pairs[0][2])}，p = {fmt_p(pairs[0][3])}）。相关不等于因果。",
                    {"type": "heatmap", "matrix": [[safe_float(x) for x in row] for row in corr.values],
                     "x_labels": cols, "y_labels": cols, "title": f"{'Spearman' if method == 'spearman' else 'Pearson'} 相关矩阵"})


def _ols(y: np.ndarray, X: np.ndarray) -> dict:
    n, k = X.shape
    beta, *_ = np.linalg.lstsq(X, y, rcond=None)
    resid = y - X @ beta
    ss_res = float((resid ** 2).sum())
    ss_tot = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - ss_res / ss_tot if ss_tot else None
    adj = 1 - (1 - r2) * (n - 1) / (n - k) if r2 is not None and n > k else None
    sigma2 = ss_res / (n - k) if n > k else np.nan
    try:
        cov = sigma2 * np.linalg.inv(X.T @ X)
        se = np.sqrt(np.diag(cov))
    except Exception:
        se = np.full(k, np.nan)
    tvals = beta / se
    pvals = 2 * st.t.sf(np.abs(tvals), n - k)
    f = ((ss_tot - ss_res) / (k - 1)) / (ss_res / (n - k)) if k > 1 and n > k and ss_res else None
    fp = st.f.sf(f, k - 1, n - k) if f is not None else None
    return {"beta": beta, "se": se, "t": tvals, "p": pvals, "r2": r2, "adj": adj,
            "f": f, "fp": fp, "resid": resid, "n": n, "k": k, "ss_res": ss_res, "ss_tot": ss_tot}


def regression(df: pd.DataFrame, p: dict) -> dict:
    ycol = p.get("y")
    xs = [c for c in (p.get("xs") or []) if c in df.columns and c != ycol]
    if not ycol or not xs:
        raise ValueError("请选择因变量与至少一个自变量")
    work = df[[ycol] + xs].copy()
    for c in [ycol] + xs:
        work[c] = pd.to_numeric(work[c], errors="coerce")
    work = work.dropna()
    if len(work) <= len(xs) + 2:
        raise ValueError("有效样本不足")
    y = work[ycol].to_numpy(float)
    X = np.column_stack([np.ones(len(work))] + [work[c].to_numpy(float) for c in xs])
    fit = _ols(y, X)
    names = ["截距"] + xs
    rows = []
    for i, name in enumerate(names):
        ci = (fit["beta"][i] - 1.96 * fit["se"][i], fit["beta"][i] + 1.96 * fit["se"][i])
        rows.append([name, fit["beta"][i], fit["se"][i], fit["t"][i], fit["p"][i],
                     ci[0], ci[1], stars(fit["p"][i])])
    coef_tbl = table(pd.DataFrame(rows, columns=["项", "系数", "标准误", "t", "p 值", "95%CI下限", "95%CI上限", "显著性"]),
                     name="回归系数")
    fit_tbl = table(pd.DataFrame([
        ["R²", fit["r2"]], ["调整 R²", fit["adj"]], ["F", fit["f"]], ["F 检验 p", fit["fp"]],
        ["样本量", fit["n"]], ["残差标准差", math.sqrt(fit["ss_res"] / (fit["n"] - fit["k"]))],
    ], columns=["指标", "数值"]), name="模型拟合")
    # VIF
    vif_rows = []
    for i, c in enumerate(xs, start=1):
        others = [j for j in range(1, len(names)) if j != i]
        if not others:
            vif_rows.append([c, 1.0])
            continue
        Xo = X[:, others]
        aux = _ols(X[:, i], Xo)
        vif = 1 / (1 - aux["r2"]) if aux["r2"] is not None and aux["r2"] < 1 else None
        vif_rows.append([c, vif])
    tables = [coef_tbl, fit_tbl, table(pd.DataFrame(vif_rows, columns=["变量", "VIF"]), name="多重共线性")]
    sig = [r[0] for r in rows[1:] if r[4] < 0.05]
    return _result("regression", [
        _metric("R²", fit["r2"]), _metric("调整 R²", fit["adj"]), _metric("F 检验 p", fit["fp"]),
        _metric("样本量", fit["n"]),
    ], tables, f"模型解释了 {fmt_num((fit['r2'] or 0) * 100)}% 的因变量变异（调整 R² = {fmt_num(fit['adj'])}）。显著自变量：{'、'.join(sig) if sig else '无'}。VIF > 10 提示严重共线性。",
                    {"type": "scatter", "points": [[safe_float(a), safe_float(b)] for a, b in
                                                   zip((X @ fit["beta"]).tolist(), fit["resid"].tolist())],
                     "x_label": "预测值", "y_label": "残差", "title": "残差 vs 预测值"})


def logistic(df: pd.DataFrame, p: dict) -> dict:
    from sklearn.linear_model import LogisticRegression
    from sklearn.metrics import roc_auc_score, accuracy_score, confusion_matrix

    ycol = p.get("y")
    xs = [c for c in (p.get("xs") or []) if c in df.columns and c != ycol]
    if not ycol or not xs:
        raise ValueError("请选择因变量与至少一个自变量")
    work = df[[ycol] + xs].copy()
    work[ycol] = pd.to_numeric(work[ycol], errors="coerce")
    for c in xs:
        work[c] = pd.to_numeric(work[c], errors="coerce")
    work = work.dropna()
    uniq = sorted(work[ycol].unique())
    if len(uniq) != 2:
        raise ValueError("因变量必须是二分类（0/1 或两个取值）")
    y = (work[ycol] == uniq[1]).astype(int).to_numpy()
    X = work[xs].to_numpy(float)
    model = LogisticRegression(max_iter=2000)
    model.fit(X, y)
    proba = model.predict_proba(X)[:, 1]
    pred = (proba >= 0.5).astype(int)
    auc = roc_auc_score(y, proba)
    acc = accuracy_score(y, pred)
    cm = confusion_matrix(y, pred, labels=[0, 1])
    # Wald 标准误
    Xd = np.column_stack([np.ones(len(X)), X])
    beta = np.r_[model.intercept_[0], model.coef_[0]]
    pr = np.clip(1 / (1 + np.exp(-(Xd @ beta))), 1e-8, 1 - 1e-8)
    W = pr * (1 - pr)
    try:
        cov = np.linalg.inv(Xd.T @ (Xd * W[:, None]))
        se = np.sqrt(np.diag(cov))
    except Exception:
        se = np.full(len(beta), np.nan)
    z = beta / se
    pv = 2 * st.norm.sf(np.abs(z))
    names = ["截距"] + xs
    rows = [[n, b, s, zz, pp, math.exp(b) if b < 700 else None, stars(pp)]
            for n, b, s, zz, pp in zip(names, beta, se, z, pv)]
    tables = [
        table(pd.DataFrame(rows, columns=["项", "系数", "标准误", "z", "p 值", "OR", "显著性"]), name="逻辑回归系数"),
        table(pd.DataFrame([["AUC", auc], ["准确率", acc], ["样本量", len(y)],
                            ["正类样本", int(y.sum())], ["负类样本", int((1 - y).sum())]],
                           columns=["指标", "数值"]), name="模型表现"),
        table(pd.DataFrame(cm, index=["实际 0", "实际 1"], columns=["预测 0", "预测 1"]), index=True, name="混淆矩阵"),
    ]
    return _result("logistic", [
        _metric("AUC", auc), _metric("准确率", acc), _metric("样本量", len(y)),
    ], tables, f"AUC = {fmt_num(auc)}，准确率 = {fmt_num(acc * 100)}%。OR > 1 表示该变量升高时事件发生几率增加；AUC 0.5 接近随机，0.7~0.8 一般，>0.8 较好。",
                    {"type": "bar", "labels": ["AUC", "准确率"],
                     "series": [{"name": "得分", "values": [auc, acc]}], "title": "模型表现"})


# ------------------------------------------------------------------ 降维与聚类
def pca(df: pd.DataFrame, p: dict) -> dict:
    from sklearn.decomposition import PCA
    from sklearn.preprocessing import StandardScaler

    cols = [c for c in (p.get("columns") or numeric_columns(df)) if c in df.columns]
    work = _clean_pairs(df, cols)
    if len(work) < 5 or len(cols) < 2:
        raise ValueError("PCA 需要至少 2 个数值列与 5 条完整样本")
    Z = StandardScaler().fit_transform(work[cols])
    model = PCA().fit(Z)
    scores = model.transform(Z)
    evr = model.explained_variance_ratio_
    loadings = pd.DataFrame(model.components_[:min(5, len(cols))].T, index=cols,
                            columns=[f"PC{i + 1}" for i in range(min(5, len(cols)))])
    ev = table(pd.DataFrame({
        "主成分": [f"PC{i + 1}" for i in range(len(evr))],
        "特征值": model.explained_variance_,
        "解释方差%": evr * 100,
        "累计%": np.cumsum(evr) * 100,
    }), name="解释方差")
    tables = [ev, table(loadings.round(3), index=True, name="载荷矩阵（前 5 个主成分）")]
    group_col = p.get("group")
    chart = {"type": "scatter", "x": "PC1", "y": "PC2", "title": "PCA 得分图"}
    if group_col and group_col in df.columns:
        # 对齐 group（work 的索引）
        grp = df.loc[work.index, group_col].astype(str).tolist()
        chart["groups"] = grp
    return _result("pca", [
        _metric("PC1 解释方差", evr[0] * 100, "%"),
        _metric("前 2 成分累计", evr[:2].sum() * 100, "%"),
        _metric("样本量", len(work)),
    ], tables, f"PC1 解释 {fmt_num(evr[0] * 100)}% 的方差，前两个主成分累计 {fmt_num(evr[:2].sum() * 100)}%。载荷绝对值越大，说明该原始变量对该主成分贡献越大。",
                    chart, scores=[[safe_float(x) for x in row[:2]] for row in scores])


def kmeans(df: pd.DataFrame, p: dict) -> dict:
    from sklearn.cluster import KMeans
    from sklearn.decomposition import PCA
    from sklearn.metrics import silhouette_score
    from sklearn.preprocessing import StandardScaler

    cols = [c for c in (p.get("columns") or numeric_columns(df)) if c in df.columns]
    work = _clean_pairs(df, cols)
    k = int(p.get("k", 3))
    if len(work) < max(6, k + 1) or len(cols) < 1:
        raise ValueError("样本或变量不足")
    if not 2 <= k <= min(10, len(work) - 1):
        raise ValueError("K 需在 2~10 之间且小于样本量")
    Z = StandardScaler().fit_transform(work[cols])
    model = KMeans(n_clusters=k, n_init=10, random_state=42).fit(Z)
    labels = model.labels_
    try:
        sil = silhouette_score(Z, labels) if len(set(labels)) > 1 else None
    except Exception:
        sil = None
    centers = pd.DataFrame(model.cluster_centers_, columns=cols)
    centers.insert(0, "簇", [f"簇 {i + 1}" for i in range(k)])
    sizes = pd.Series(labels).value_counts().sort_index()
    size_tbl = table(pd.DataFrame({"簇": [f"簇 {i + 1}" for i in sizes.index], "样本数": sizes.values}),
                     name="簇规模")
    # 2D 投影
    pca2 = PCA(n_components=2).fit_transform(Z)
    chart = {"type": "scatter", "x": "PC1", "y": "PC2", "title": f"K-Means 聚类（K={k}）",
             "groups": [f"簇 {i + 1}" for i in labels]}
    return _result("kmeans", [
        _metric("K", k), _metric("轮廓系数", sil), _metric("样本量", len(work)),
        _metric("最小簇", int(sizes.min())),
    ], [size_tbl, table(centers.round(3), name="标准化簇中心")],
                    f"K = {k}，轮廓系数 {fmt_num(sil)}（越接近 1 越好，>0.5 通常较清晰）。最小簇 {int(sizes.min())} 个样本，过小说明 K 可能偏大。",
                    chart, scores=[[safe_float(x) for x in row] for row in pca2])


# ------------------------------------------------------------------ 时间序列
def timeseries(df: pd.DataFrame, p: dict) -> dict:
    date_col, val_col = p.get("date"), p.get("value")
    if not date_col or not val_col:
        raise ValueError("请选择日期列与数值列")
    work = df[[date_col, val_col]].copy()
    work[date_col] = pd.to_datetime(work[date_col], errors="coerce")
    work[val_col] = pd.to_numeric(work[val_col], errors="coerce")
    work = work.dropna().sort_values(date_col)
    if len(work) < 8:
        raise ValueError("时间序列至少需要 8 条有效记录")
    freq = p.get("freq", "D")
    agg = p.get("agg", "sum")
    s = work.set_index(date_col)[val_col].resample(freq).agg(agg).dropna()
    if len(s) < 5:
        raise ValueError("聚合后数据点不足，请换更细的频率")
    periods = max(1, min(60, int(p.get("periods", 7))))
    window = min(7, max(2, len(s) // 4))
    ma = s.rolling(window, min_periods=1).mean()
    t = np.arange(len(s))
    coef = np.polyfit(t, s.values, 1) if len(s) >= 2 else [0, s.mean()]
    trend = np.polyval(coef, t)
    # 季节项：按周期位置取去趋势残差均值
    season_len = 7 if freq == "D" else 4 if freq in ("W", "QE") else 12
    residual = s.values - trend
    phase = np.arange(len(s)) % season_len
    seasonal = np.array([residual[phase == i].mean() if (phase == i).any() else 0 for i in range(season_len)])
    forecast_t = np.arange(len(s), len(s) + periods)
    forecast = np.polyval(coef, forecast_t) + np.array([seasonal[i % season_len] for i in range(periods)])
    idx = pd.date_range(s.index[-1], periods=periods + 1, freq=freq)[1:]
    hist = pd.DataFrame({"日期": s.index.astype(str), "实际值": s.values, "移动平均": ma.values, "趋势": trend})
    fc = pd.DataFrame({"日期": idx.astype(str), "预测值": forecast})
    growth = (s.iloc[-1] / s.iloc[0] - 1) * 100 if s.iloc[0] else None
    ac = [safe_float(s.autocorr(lag=i)) for i in range(1, min(8, len(s)))]
    tbl = table(pd.concat([hist.tail(30), fc], ignore_index=True), name="序列与预测")
    return _result("timeseries", [
        _metric("数据点", len(s)), _metric("区间涨幅", growth, "%"),
        _metric("日均/期均", s.mean()), _metric("波动率", s.std() / s.mean() * 100 if s.mean() else None, "%"),
        _metric("预测期数", periods),
    ], [tbl], f"按 {freq} 聚合共 {len(s)} 个点，首尾变化 {fmt_num(growth)}%。线性趋势斜率 {fmt_num(coef[0])}/期；预测未来 {periods} 期，结果为趋势项叠加历史季节均值，仅作基线参考。",
                    {"type": "line", "x": "日期", "title": f"{val_col} 趋势与预测",
                     "series": [{"name": "实际值", "values": [to_jsonable(x) for x in hist["实际值"].tolist()] + [None] * periods},
                                {"name": "移动平均", "values": [to_jsonable(x) for x in hist["移动平均"].tolist()] + [None] * periods},
                                {"name": "预测值", "values": [None] * len(hist) + [to_jsonable(x) for x in fc["预测值"].tolist()]}],
                     "labels": hist["日期"].tolist() + fc["日期"].tolist()})


# ------------------------------------------------------------------ 生存与 A/B
def _km(time: np.ndarray, event: np.ndarray) -> tuple[pd.DataFrame, float | None]:
    order = np.argsort(time)
    time, event = time[order], event[order]
    times = np.unique(time[event == 1])
    surv = 1.0
    rows = []
    n_total = len(time)
    for t0 in times:
        at_risk = int((time >= t0).sum())
        d = int(((time == t0) & (event == 1)).sum())
        if at_risk == 0:
            continue
        surv *= (1 - d / at_risk)
        rows.append([t0, at_risk, d, surv])
    df = pd.DataFrame(rows, columns=["时间", "风险集", "事件数", "生存率"])
    median = None
    below = df[df["生存率"] <= 0.5]
    if len(below):
        median = float(below.iloc[0]["时间"])
    return df, median


def survival(df: pd.DataFrame, p: dict) -> dict:
    tcol, ecol = p.get("time"), p.get("event")
    if not tcol or not ecol:
        raise ValueError("请选择时间与事件列")
    work = df[[tcol, ecol] + ([p["group"]] if p.get("group") in df.columns else [])].copy()
    work[tcol] = pd.to_numeric(work[tcol], errors="coerce")
    work[ecol] = pd.to_numeric(work[ecol], errors="coerce")
    work = work.dropna(subset=[tcol, ecol])
    work = work[work[tcol] >= 0]
    if len(work) < 10:
        raise ValueError("生存分析至少需要 10 条有效记录")
    groups = {}
    gcol = p.get("group")
    if gcol and gcol in work.columns:
        for name, g in work.groupby(gcol, observed=True):
            if len(g) >= 3:
                groups[str(name)] = g
    else:
        groups["全部"] = work
    if not groups:
        raise ValueError("分组后有效样本不足")
    tables, metrics, curves = [], [], []
    max_t = 0
    for name, g in groups.items():
        km, med = _km(g[tcol].to_numpy(float), (g[ecol] > 0).astype(int).to_numpy())
        max_t = max(max_t, int(km["时间"].max()) if len(km) else 0)
        tables.append(table(km, name=f"KM：{name}"))
        metrics += [_metric(f"{name} 中位生存", med), _metric(f"{name} 事件数", int((g[ecol] > 0).sum()))]
        curves.append({"name": name,
                       "x": [0.0] + [float(x) for x in km["时间"].tolist()],
                       "y": [1.0] + [float(x) for x in km["生存率"].tolist()]})
    interp = "；".join(f"{m['label']} = {fmt_num(m['value'])}" for m in metrics if "中位" in m["label"])
    if len(groups) >= 2:
        # log-rank
        all_times = np.unique(work.loc[work[ecol] > 0, tcol].values)
        O = np.zeros(len(groups)); E = np.zeros(len(groups)); V = np.zeros((len(groups), len(groups)))
        names = list(groups)
        for t0 in all_times:
            at_risk = np.array([(g[tcol] >= t0).sum() for g in groups.values()], dtype=float)
            d = np.array([((g[tcol] == t0) & (g[ecol] > 0)).sum() for g in groups.values()], dtype=float)
            n = at_risk.sum(); dd = d.sum()
            if n <= 1 or dd == 0:
                continue
            O += d
            E += dd * at_risk / n
            for i in range(len(groups)):
                for j in range(len(groups)):
                    if i == j:
                        V[i, i] += dd * (at_risk[i] / n) * (1 - at_risk[i] / n) * (n - dd) / (n - 1)
                    else:
                        V[i, j] -= dd * (at_risk[i] / n) * (at_risk[j] / n) * (n - dd) / (n - 1)
        try:
            chi2 = float((O - E) @ np.linalg.pinv(V) @ (O - E))
            pv = float(st.chi2.sf(chi2, len(groups) - 1))
            tables.append(table(pd.DataFrame({"组别": names, "观察事件": O, "期望事件": E}),
                                name="log-rank 观察/期望"))
            interp += f" log-rank χ² = {fmt_num(chi2)}，{p_text(pv)}。"
        except Exception:
            pass
    chart = {"type": "step", "title": "Kaplan-Meier 生存曲线", "series": curves,
             "x_label": "随访时间", "y_label": "生存率"}
    return _result("survival", metrics, tables, interp, chart)


def ab_test(df: pd.DataFrame, p: dict) -> dict:
    gcol, scol = p.get("group"), p.get("success")
    if not gcol or not scol:
        raise ValueError("请选择实验分组列与转化标记列")
    work = df[[gcol, scol]].dropna().copy()
    work[scol] = pd.to_numeric(work[scol], errors="coerce")
    work = work.dropna()
    levels = list(work[gcol].astype(str).unique())
    if len(levels) != 2:
        raise ValueError("实验分组必须恰好有 2 个取值")
    control, treat = levels[0], levels[1]
    for lv in levels:
        if str(lv).lower() in ("control", "对照", "对照组", "a", "a组"):
            control = lv
        if str(lv).lower() in ("treatment", "试验", "试验组", "b", "b组"):
            treat = lv
    c = work[work[gcol].astype(str) == str(control)][scol]
    t = work[work[gcol].astype(str) == str(treat)][scol]
    n1, n2 = len(c), len(t)
    x1, x2 = int((c > 0).sum()), int((t > 0).sum())
    if n1 == 0 or n2 == 0:
        raise ValueError("两组样本不能为空")
    p1, p2 = x1 / n1, x2 / n2
    diff = p2 - p1
    se = math.sqrt(p1 * (1 - p1) / n1 + p2 * (1 - p2) / n2)
    z = diff / se if se else None
    pv = 2 * st.norm.sf(abs(z)) if z is not None else None
    ci = (diff - 1.96 * se, diff + 1.96 * se)
    lift = diff / p1 if p1 else None
    alpha = float(p.get("alpha", 0.05))
    # 近似功效
    power = None
    if se:
        ncp = abs(diff) / se
        power = float(st.norm.cdf(ncp - st.norm.ppf(1 - alpha / 2)) + st.norm.cdf(-ncp - st.norm.ppf(1 - alpha / 2)))
    tbl = table(pd.DataFrame([
        [control, n1, x1, p1], [treat, n2, x2, p2],
    ], columns=["组别", "样本量", "转化数", "转化率"]), name="分组转化")
    return _result("ab_test", [
        _metric("对照组转化率", p1 * 100, "%"), _metric("实验组转化率", p2 * 100, "%"),
        _metric("绝对提升", diff * 100, "pp"), _metric("相对提升", (lift or 0) * 100, "%"),
        _metric("p 值", pv), _metric("95%CI", f"[{ci[0]*100:.2f}, {ci[1]*100:.2f}] pp"),
        _metric("近似功效", (power or 0) * 100, "%"),
    ], [tbl], f"{control} 转化率 {fmt_num(p1*100)}%，{treat} 为 {fmt_num(p2*100)}%，相对提升 {fmt_num((lift or 0)*100)}%；{p_text(pv, alpha)}。区间跨 0 时结论不稳。",
                    {"type": "bar", "labels": [str(control), str(treat)],
                     "series": [{"name": "转化率%", "values": [p1 * 100, p2 * 100]}], "title": "A/B 转化率"})


def sample_size(df: pd.DataFrame, p: dict) -> dict:
    baseline = float(p.get("baseline", 0.1))
    mde = float(p.get("mde", 0.1))
    alpha = float(p.get("alpha", 0.05))
    power = float(p.get("power", 0.8))
    if not (0 < baseline < 1) or mde <= 0:
        raise ValueError("基线转化率需在 0~1，MDE 需大于 0")
    p2 = min(0.999999, baseline * (1 + mde))
    pbar = (baseline + p2) / 2
    za, zb = st.norm.ppf(1 - alpha / 2), st.norm.ppf(power)
    n = ((za * math.sqrt(2 * pbar * (1 - pbar)) + zb * math.sqrt(baseline * (1 - baseline) + p2 * (1 - p2))) ** 2) / ((p2 - baseline) ** 2)
    n = int(math.ceil(n))
    return _result("sample_size", [
        _metric("每组所需样本", n), _metric("总样本", n * 2), _metric("实验组目标转化率", p2 * 100, "%"),
        _metric("可检测绝对提升", (p2 - baseline) * 100, "pp"),
    ], [table(pd.DataFrame([["基线转化率", baseline], ["相对 MDE", mde], ["目标转化率", p2],
                            ["α", alpha], ["功效", power], ["每组样本", n], ["总样本", n * 2]],
                           columns=["参数", "数值"]), name="样本量测算")],
                    f"在基线 {fmt_num(baseline*100)}%、相对提升 {fmt_num(mde*100)}%、α={alpha}、功效 {power} 下，每组至少需要 {n} 个样本，总计 {n*2} 个。样本量按两比例正态近似估算。",
                    {"type": "bar", "labels": ["每组样本", "总样本"],
                     "series": [{"name": "样本量", "values": [n, n * 2]}], "title": "样本量需求"})


# ------------------------------------------------------------------ 调度
def run_stats(df: pd.DataFrame, method: str, params: dict | None = None) -> dict:
    params = params or {}
    funcs = {
        "descriptive": descriptive, "normality": normality, "variance": variance,
        "t_one": t_one, "t_two": t_two, "t_paired": t_paired, "anova": anova,
        "mannwhitney": mannwhitney, "wilcoxon": wilcoxon, "kruskal": kruskal,
        "chi_square": chi_square, "fisher": fisher, "correlation": correlation,
        "regression": regression, "logistic": logistic, "pca": pca, "kmeans": kmeans,
        "timeseries": timeseries, "survival": survival, "ab_test": ab_test,
        "sample_size": sample_size,
    }
    if method not in funcs:
        raise ValueError(f"未知统计方法：{method}")
    return funcs[method](df, params)
