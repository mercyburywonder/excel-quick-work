"""最优化与模拟：线性/整数/非线性规划 + 蒙特卡洛。"""
from __future__ import annotations

import math
from typing import Any

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, linprog, milp, minimize, minimize_scalar

from .utils import safe_float, table, to_jsonable

OPTIMIZE_MODELS = [
    {
        "id": "production", "label": "生产组合优化", "type": "线性规划",
        "desc": "在人工、原料、需求上限约束下，决定各产品产量使利润最大。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "products": [
                {"name": "产品A", "profit": 40, "labor": 2, "material": 3, "demand": 60},
                {"name": "产品B", "profit": 30, "labor": 1, "material": 4, "demand": 80},
                {"name": "产品C", "profit": 55, "labor": 3, "material": 2, "demand": 40},
            ],
            "labor_available": 180, "material_available": 240,
        }}],
    },
    {
        "id": "transport", "label": "运输调度", "type": "线性规划",
        "desc": "多产地、多销地的运输成本最小化，自动给出调运矩阵。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "supply": [120, 80, 100], "demand": [90, 110, 100],
            "cost": [[8, 6, 10], [9, 12, 7], [7, 8, 6]],
            "origins": ["工厂1", "工厂2", "工厂3"], "destinations": ["区域A", "区域B", "区域C"],
        }}],
    },
    {
        "id": "staffing", "label": "排班覆盖", "type": "整数规划",
        "desc": "每天开始上班的人数取整数，满足每日人力需求且总人数最少。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "demand": [18, 22, 26, 24, 20, 16, 14], "shift_length": 5,
            "days": ["周一", "周二", "周三", "周四", "周五", "周六", "周日"],
        }}],
    },
    {
        "id": "knapsack", "label": "背包选择", "type": "0-1 整数规划",
        "desc": "在容量限制下选择项目/投资/货物组合，使总价值最大。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "capacity": 15,
            "items": [
                {"name": "项目A", "weight": 4, "value": 8},
                {"name": "项目B", "weight": 5, "value": 11},
                {"name": "项目C", "weight": 6, "value": 13},
                {"name": "项目D", "weight": 3, "value": 6},
                {"name": "项目E", "weight": 7, "value": 15},
            ],
        }}],
    },
    {
        "id": "portfolio", "label": "投资组合优化", "type": "非线性规划",
        "desc": "均值-方差模型：在预算约束下平衡预期收益与风险，输出最优权重。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "names": ["股票", "债券", "黄金", "现金"],
            "expected_returns": [0.12, 0.045, 0.07, 0.02],
            "covariance": [[0.045, 0.006, 0.004, 0.001],
                           [0.006, 0.008, 0.002, 0.0005],
                           [0.004, 0.002, 0.018, 0.001],
                           [0.001, 0.0005, 0.001, 0.0002]],
            "risk_aversion": 2.5,
        }}],
    },
    {
        "id": "pricing", "label": "定价优化", "type": "非线性规划",
        "desc": "需求随价格弹性变化，求解利润最大化的价格与销量。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "base_price": 100, "base_demand": 1000, "elasticity": 1.8,
            "unit_cost": 35, "fixed_cost": 12000,
        }}],
    },
    {
        "id": "monte_carlo", "label": "利润蒙特卡洛模拟", "type": "随机模拟",
        "desc": "对需求、成本等不确定变量抽样，估计利润分布、亏损概率与 VaR。",
        "params": [{"key": "data", "type": "json", "label": "模型参数", "default": {
            "price": 120, "unit_cost": 55, "fixed_cost": 8000,
            "demand_mean": 260, "demand_sd": 55, "demand_dist": "normal",
            "cost_sd": 6, "n_sim": 5000, "seed": 42,
        }}],
    },
]

MODEL_MAP = {m["id"]: m for m in OPTIMIZE_MODELS}


def catalog() -> dict:
    return {"models": OPTIMIZE_MODELS}


def _result(model: str, metrics: list[dict], tables: list[dict], interpretation: str,
            chart: dict | None = None, **extra) -> dict:
    meta = MODEL_MAP.get(model, {})
    out = {"model": model, "label": meta.get("label", model), "type": meta.get("type", ""),
           "metrics": metrics, "tables": tables, "interpretation": interpretation,
           "chart": chart or {}}
    out.update(extra)
    return out


def _metric(label: str, value: Any, unit: str = "") -> dict:
    return {"label": label, "value": to_jsonable(value), "unit": unit}


def _require(data: dict, keys: list[str]) -> None:
    missing = [k for k in keys if k not in data]
    if missing:
        raise ValueError("缺少参数：" + "、".join(missing))


def _linprog_result(res) -> dict:
    if not res.success:
        raise ValueError(f"求解失败：{res.message}")
    return {"x": res.x, "fun": res.fun, "status": res.status, "message": res.message}


def production(data: dict) -> dict:
    _require(data, ["products", "labor_available", "material_available"])
    products = data["products"]
    if not products:
        raise ValueError("至少一个产品")
    n = len(products)
    c = -np.array([float(p["profit"]) for p in products])
    A = [
        [float(p.get("labor", 0)) for p in products],
        [float(p.get("material", 0)) for p in products],
    ]
    b = [float(data["labor_available"]), float(data["material_available"])]
    bounds = [(0, float(p.get("demand", np.inf))) for p in products]
    res = linprog(c, A_ub=np.array(A), b_ub=np.array(b), bounds=bounds, method="highs")
    out = _linprog_result(res)
    x = out["x"]
    rows = []
    for p, q in zip(products, x):
        rows.append([p["name"], q, p.get("profit", 0), q * p.get("profit", 0),
                     p.get("labor", 0) * q, p.get("material", 0) * q, p.get("demand", None)])
    plan = table(pd.DataFrame(rows, columns=["产品", "最优产量", "单位利润", "利润贡献",
                                             "人工占用", "原料占用", "需求上限"]), name="最优生产计划")
    labor_used = sum(float(p.get("labor", 0)) * q for p, q in zip(products, x))
    mat_used = sum(float(p.get("material", 0)) * q for p, q in zip(products, x))
    shadow = []
    try:
        for name, slack, marg in zip(["人工", "原料"], res.ineqlin.residual, res.ineqlin.marginals):
            shadow.append([name, float(slack), float(marg), "约束紧" if abs(slack) < 1e-7 else "有富余"])
    except Exception:
        pass
    tables = [plan]
    if shadow:
        tables.append(table(pd.DataFrame(shadow, columns=["资源", "剩余量", "影子价格", "状态"]), name="资源影子价格"))
    return _result("production", [
        _metric("最大利润", -out["fun"]), _metric("人工使用", labor_used),
        _metric("原料使用", mat_used), _metric("求解状态", "最优"),
    ], tables,
                    f"最优总利润为 {safe_float(-out['fun']):,.2f}。影子价格表示该资源每增加 1 单位带来的利润增量；剩余量为 0 的资源是当前瓶颈。",
                    {"type": "bar", "labels": [p["name"] for p in products],
                     "series": [{"name": "最优产量", "values": [safe_float(v) for v in x]}],
                     "title": "最优生产组合"})


def transport(data: dict) -> dict:
    _require(data, ["supply", "demand", "cost"])
    supply = np.array(data["supply"], float)
    demand = np.array(data["demand"], float)
    cost = np.array(data["cost"], float)
    m, n = cost.shape
    if len(supply) != m or len(demand) != n:
        raise ValueError("供应量/需求量与成本矩阵维度不一致")
    if abs(supply.sum() - demand.sum()) > 1e-6:
        raise ValueError(f"总供应 {supply.sum():g} 与总需求 {demand.sum():g} 不平衡")
    c = cost.reshape(-1)
    A_eq, b_eq = [], []
    for i in range(m):
        row = np.zeros(m * n); row[i * n:(i + 1) * n] = 1
        A_eq.append(row); b_eq.append(supply[i])
    for j in range(n):
        row = np.zeros(m * n); row[j::n] = 1
        A_eq.append(row); b_eq.append(demand[j])
    res = linprog(c, A_eq=np.array(A_eq), b_eq=np.array(b_eq), bounds=(0, None), method="highs")
    out = _linprog_result(res)
    flows = out["x"].reshape(m, n)
    names_o = data.get("origins") or [f"产地{i+1}" for i in range(m)]
    names_d = data.get("destinations") or [f"销地{j+1}" for j in range(n)]
    flow_df = pd.DataFrame(flows.round(2), index=names_o, columns=names_d)
    flow_df["合计"] = flow_df.sum(axis=1)
    total_cost = float((flows * cost).sum())
    return _result("transport", [
        _metric("最小总成本", total_cost), _metric("调运总量", float(flows.sum())),
        _metric("求解状态", "最优"),
    ], [table(flow_df, index=True, name="最优调运矩阵"),
        table(pd.DataFrame({"产地": names_o, "供应": supply, "运出": flows.sum(axis=1)}),
              name="供应平衡")],
                    f"最小运输成本为 {total_cost:,.2f}。调运矩阵中非零单元格即为建议路线；若某产地/销地同时出现剩余与缺口，检查数据平衡。",
                    {"type": "heatmap", "matrix": [[safe_float(x) for x in row] for row in flows],
                     "x_labels": names_d, "y_labels": names_o, "title": "最优调运量"})


def staffing(data: dict) -> dict:
    _require(data, ["demand", "shift_length"])
    demand = np.array(data["demand"], float)
    days = int(len(demand))
    L = int(data["shift_length"])
    if L <= 0:
        raise ValueError("班次长度需大于 0")
    # 变量 x_i：第 i 天开始上班的人数；第 d 天覆盖 = sum_{i: i..i+L-1 covers d}
    A = np.zeros((days, days))
    for d in range(days):
        for i in range(days):
            covered = [(i + k) % days for k in range(L)]
            if d in covered:
                A[d, i] = 1
    res = milp(c=np.ones(days), constraints=LinearConstraint(A, lb=demand, ub=np.inf),
               integrality=np.ones(days), bounds=Bounds(0, np.inf))
    if not res.success:
        raise ValueError(f"求解失败：{res.message}")
    x = np.round(res.x).astype(int)
    rows = [[data.get("days", [f"第{i+1}天" for i in range(days)])[d], demand[d],
             int(A[d] @ x), int(A[d] @ x - demand[d])] for d in range(days)]
    schedule = table(pd.DataFrame(rows, columns=["日期", "需求人数", "覆盖人数", "富余"]), name="每日覆盖")
    start = table(pd.DataFrame({"开始日期": data.get("days", [f"第{i+1}天" for i in range(days)]),
                                "上班人数": x}), name="排班方案")
    return _result("staffing", [
        _metric("最少总人数", int(x.sum())), _metric("每日需求合计", int(demand.sum())),
        _metric("班次长度", L, "天"),
    ], [start, schedule], f"最少需要 {int(x.sum())} 人（按开始日期排班）。覆盖人数已满足每日需求；若某天富余较多，可尝试更短的班次或调整需求。",
                    {"type": "bar", "labels": [str(d) for d in data.get("days", [f"第{i+1}天" for i in range(days)])],
                     "series": [{"name": "需求", "values": demand.tolist()},
                                {"name": "覆盖", "values": (A @ x).tolist()}], "title": "每日人力覆盖"})


def knapsack(data: dict) -> dict:
    _require(data, ["capacity", "items"])
    items = data["items"]
    w = np.array([float(i["weight"]) for i in items])
    v = np.array([float(i["value"]) for i in items])
    res = milp(c=-v, constraints=LinearConstraint(w, lb=-np.inf, ub=float(data["capacity"])),
               integrality=np.ones(len(items)), bounds=Bounds(0, 1))
    if not res.success:
        raise ValueError(f"求解失败：{res.message}")
    x = np.round(res.x).astype(int)
    rows = [[i["name"], i["weight"], i["value"], int(sel), i["weight"] * sel, i["value"] * sel]
            for i, sel in zip(items, x)]
    rows.append(["合计", float(w @ x), float(v @ x), int(x.sum()), float(w @ x), float(v @ x)])
    return _result("knapsack", [
        _metric("最大总价值", float(v @ x)), _metric("使用容量", float(w @ x)),
        _metric("容量上限", float(data["capacity"])), _metric("入选项目", int(x.sum())),
    ], [table(pd.DataFrame(rows, columns=["项目", "重量", "价值", "是否入选", "占用容量", "贡献价值"]), name="背包选择")],
                    f"最优总价值 {float(v @ x):,.2f}，使用容量 {float(w @ x):g}/{float(data['capacity']):g}。入选项目为：" + "、".join(i["name"] for i, s in zip(items, x) if s) + "。",
                    {"type": "bar", "labels": [i["name"] for i in items],
                     "series": [{"name": "价值", "values": [float(i["value"]) for i in items]},
                                {"name": "入选", "values": [int(s) * float(i["value"]) for i, s in zip(items, x)]}],
                     "title": "项目价值与入选"})


def portfolio(data: dict) -> dict:
    _require(data, ["expected_returns", "covariance"])
    mu = np.array(data["expected_returns"], float)
    C = np.array(data["covariance"], float)
    n = len(mu)
    if C.shape != (n, n):
        raise ValueError("协方差矩阵维度需与资产数量一致")
    lam = float(data.get("risk_aversion", 2.0))
    names = data.get("names") or [f"资产{i+1}" for i in range(n)]

    def obj(w):
        return -(mu @ w - 0.5 * lam * w @ C @ w)

    cons = [{"type": "eq", "fun": lambda w: w.sum() - 1}]
    res = minimize(obj, np.ones(n) / n, method="SLSQP", bounds=[(0, 1)] * n,
                   constraints=cons, options={"maxiter": 1000, "ftol": 1e-12})
    if not res.success:
        raise ValueError(f"求解失败：{res.message}")
    w = np.clip(res.x, 0, 1)
    w = w / w.sum()
    ret = float(mu @ w)
    risk = float(math.sqrt(w @ C @ w))
    sharpe = ret / risk if risk else None
    rows = [[name, wi, wi * ret] for name, wi in zip(names, w)]
    return _result("portfolio", [
        _metric("预期年化收益", ret * 100, "%"), _metric("组合波动率", risk * 100, "%"),
        _metric("夏普比率", sharpe), _metric("风险厌恶系数", lam),
    ], [table(pd.DataFrame(rows, columns=["资产", "最优权重", "收益贡献"]), name="最优权重")],
                    f"在风险厌恶系数 {lam} 下，组合预期收益 {ret*100:.2f}%、波动率 {risk*100:.2f}%、夏普比率 {safe_float(sharpe):.2f}。权重为 0 的资产在当前参数下不具吸引力；提高风险厌恶会偏向低波动资产。",
                    {"type": "bar", "labels": names,
                     "series": [{"name": "权重%", "values": [safe_float(x * 100) for x in w]}],
                     "title": "最优资产配置"})


def pricing(data: dict) -> dict:
    _require(data, ["base_price", "base_demand", "elasticity", "unit_cost"])
    base_price = float(data["base_price"])
    base_demand = float(data["base_demand"])
    e = float(data["elasticity"])
    unit_cost = float(data["unit_cost"])
    fixed = float(data.get("fixed_cost", 0))

    def profit(price):
        demand = base_demand * (price / base_price) ** (-e)
        return (price - unit_cost) * demand - fixed

    res = minimize_scalar(lambda p: -profit(p), bounds=(unit_cost * 1.001, base_price * 5),
                          method="bounded", options={"xatol": 1e-6})
    if not res.success:
        raise ValueError("定价优化失败")
    best = float(res.x)
    demand = base_demand * (best / base_price) ** (-e)
    prof = profit(best)
    prices = np.linspace(unit_cost * 1.01, base_price * 3, 80)
    curve = [{"price": float(p), "profit": float(profit(p)), "demand": float(base_demand * (p / base_price) ** (-e))}
             for p in prices]
    return _result("pricing", [
        _metric("最优价格", best), _metric("最优销量", demand), _metric("最大利润", prof),
        _metric("成本加成率", (best / unit_cost - 1) * 100, "%"),
    ], [table(pd.DataFrame(curve[::8]).rename(columns={"price": "价格", "profit": "利润", "demand": "需求"}),
              name="价格-利润曲线（抽样）")],
                    f"最优价格约 {best:,.2f}，对应需求 {demand:,.1f}、利润 {prof:,.2f}。需求弹性 {e} > 1 时，降价带来的销量增长可能抵消单价下降；弹性 < 1 时相反。",
                    {"type": "line", "x": "价格", "title": "价格-利润曲线",
                     "labels": [str(round(c["price"], 2)) for c in curve],
                     "series": [{"name": "利润", "values": [c["profit"] for c in curve]}],
                     "marker": {"x": str(round(best, 2)), "y": prof, "label": "最优价格"}})


def monte_carlo(data: dict) -> dict:
    _require(data, ["price", "unit_cost", "demand_mean", "demand_sd"])
    n = int(data.get("n_sim", 5000))
    if n < 100 or n > 200000:
        raise ValueError("模拟次数需在 100~200000")
    rng = np.random.default_rng(int(data.get("seed", 42)))
    dist = str(data.get("demand_dist", "normal")).lower()
    mu, sd = float(data["demand_mean"]), float(data["demand_sd"])
    if dist == "lognormal":
        sigma = math.sqrt(math.log(1 + (sd / mu) ** 2)) if mu > 0 else 0.5
        demand = rng.lognormal(mean=math.log(max(mu, 1e-9)) - 0.5 * sigma ** 2, sigma=sigma, size=n)
    elif dist == "triangular":
        lo = max(0, mu - 2 * sd); hi = mu + 2 * sd
        demand = rng.triangular(lo, mu, hi, size=n)
    else:
        demand = rng.normal(mu, sd, size=n)
    demand = np.maximum(0, demand)
    cost_sd = float(data.get("cost_sd", 0))
    unit_cost = np.maximum(0, rng.normal(float(data["unit_cost"]), cost_sd, size=n)) if cost_sd > 0 else np.full(n, float(data["unit_cost"]))
    profit = (float(data["price"]) - unit_cost) * demand - float(data.get("fixed_cost", 0))
    pct = np.percentile(profit, [5, 25, 50, 75, 95])
    prob_loss = float((profit < 0).mean())
    var95 = float(-np.percentile(profit, 5))
    hist, edges = np.histogram(profit, bins=30)
    chart = {"type": "histogram", "values": [safe_float(x) for x in profit[:2000]],
             "title": "利润模拟分布"}
    sample = pd.DataFrame({"模拟": np.arange(1, 21), "需求": demand[:20], "单位成本": unit_cost[:20],
                           "利润": profit[:20]}).round(2)
    return _result("monte_carlo", [
        _metric("模拟次数", n), _metric("期望利润", float(profit.mean())),
        _metric("利润标准差", float(profit.std())), _metric("亏损概率", prob_loss * 100, "%"),
        _metric("VaR 95%（利润下限）", float(np.percentile(profit, 5))),
        _metric("盈利概率", (1 - prob_loss) * 100, "%"),
    ], [table(pd.DataFrame([
        ["P5", pct[0]], ["P25", pct[1]], ["中位数", pct[2]], ["P75", pct[3]], ["P95", pct[4]],
        ["均值", profit.mean()], ["亏损概率", prob_loss], ["VaR 95%", var95],
    ], columns=["指标", "数值"]), name="利润分布摘要"), table(sample, name="模拟样本（前 20 次）")],
                    f"在 {n:,} 次模拟中，期望利润 {profit.mean():,.2f}，亏损概率 {prob_loss*100:.2f}%，95% 情形下利润不低于 {np.percentile(profit,5):,.2f}。需求波动越大，利润分布越宽，亏损概率上升。",
                    chart)


def run_optimize(model: str, params: dict | None = None) -> dict:
    params = params or {}
    data = params.get("data", params)
    funcs = {
        "production": production, "transport": transport, "staffing": staffing,
        "knapsack": knapsack, "portfolio": portfolio, "pricing": pricing,
        "monte_carlo": monte_carlo,
    }
    if model not in funcs:
        raise ValueError(f"未知优化模型：{model}")
    return funcs[model](data)
