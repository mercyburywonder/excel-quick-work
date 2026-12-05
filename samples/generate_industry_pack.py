"""生成多行业、多表演示数据（固定随机种子，可重复）。

运行：
    python samples/generate_industry_pack.py

输出：
    samples/data/retail_*.csv
    samples/data/healthcare_*.csv
    samples/data/saas_*.csv
    samples/data/manufacturing_*.csv
    samples/data/finance_*.csv
    samples/data/marketing_*.csv
    samples/data/industry_pack.json

数据均为合成数据，可用于演示字段映射、关系推断、清洗、透视、
质量规则和行业报表；不包含真实个人或企业信息。
"""
from __future__ import annotations

import csv
import json
import random
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "data"
OUT.mkdir(parents=True, exist_ok=True)
random.seed(20251201)

INDUSTRIES: list[dict] = []


def write_csv(name: str, headers: list[str], rows: list[list]) -> None:
    path = OUT / name
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        writer.writerows(rows)
    print(f"{path.name:34} {len(rows):5} rows  {path.stat().st_size:8} B")


def money(value: float) -> float:
    return round(max(0.0, value), 2)


def add_industry(key: str, label: str, industry: str, tables: list[dict],
                 description: str, analyses: list[str]) -> None:
    INDUSTRIES.append({
        "id": key,
        "label": label,
        "industry": industry,
        "description": description,
        "tables": tables,
        "analyses": analyses,
    })


# ---------------------------------------------------------------- 零售
stores = [
    ["S01", "上海静安店", "华东", "上海", "旗舰店", 2016],
    ["S02", "杭州西湖店", "华东", "杭州", "标准店", 2018],
    ["S03", "北京朝阳店", "华北", "北京", "旗舰店", 2015],
    ["S04", "天津和平店", "华北", "天津", "标准店", 2019],
    ["S05", "广州天河店", "华南", "广州", "旗舰店", 2017],
    ["S06", "深圳南山店", "华南", "深圳", "标准店", 2020],
    ["S07", "成都高新店", "西南", "成都", "标准店", 2021],
    ["S08", "重庆江北店", "西南", "重庆", "社区店", 2022],
]
write_csv("retail_stores.csv",
          ["store_id", "store_name", "region", "city", "store_type", "opened_year"], stores)

categories = {
    "食品饮料": [("坚果礼盒", 48, 79), ("精品咖啡", 32, 58), ("低糖饼干", 18, 35)],
    "家居日用": [("香薰蜡烛", 26, 49), ("收纳盒", 22, 45), ("保温杯", 58, 109)],
    "美妆个护": [("氨基酸洁面", 42, 79), ("防晒乳", 56, 99), ("护手霜", 21, 39)],
    "数码配件": [("无线鼠标", 69, 129), ("快充头", 45, 89), ("蓝牙音箱", 118, 219)],
}
products = []
for idx, (category, items) in enumerate(categories.items(), 1):
    for j, (name, cost, price) in enumerate(items, 1):
        products.append([
            f"P{idx:02d}{j:02d}", name, category, cost, price,
            random.choice(["华东仓", "华北仓", "华南仓"]),
        ])
write_csv("retail_products.csv",
          ["product_id", "product_name", "category", "unit_cost", "list_price", "warehouse"],
          products)

retail_rows = []
for i in range(1, 721):
    store = random.choices(stores, [3, 2, 3, 2, 3, 2, 2, 1])[0]
    product = random.choice(products)
    channel = {"旗舰店": "门店", "标准店": random.choice(["门店", "电商"]),
               "社区店": random.choice(["门店", "社群"])}[store[4]]
    units = random.randint(1, 6)
    if channel == "电商":
        units += random.randint(0, 5)
    discount = random.choices([0.0, 0.05, 0.1, 0.15, 0.2], [0.42, 0.24, 0.18, 0.11, 0.05])[0]
    unit_price = round(product[4] * random.uniform(0.94, 1.08), 2)
    revenue = money(units * unit_price * (1 - discount))
    cost = money(units * product[3])
    d = date(2025, 1, 1) + timedelta(days=random.randint(0, 364))
    retail_rows.append([
        f"R{i:06d}", d.isoformat(), store[0], product[0], channel,
        units, unit_price, discount, revenue, cost,
        random.choices(["新客", "老客"], [0.58, 0.42])[0],
        random.choice(["张敏", "李然", "王凯", "赵婷", "周航"]),
    ])
write_csv("retail_sales.csv",
          ["order_id", "order_date", "store_id", "product_id", "channel", "units",
           "unit_price", "discount", "revenue", "cost", "customer_type", "associate"],
          retail_rows)

dirty = []
for src in retail_rows[:260]:
    row = list(src)
    if random.random() < 0.07:
        dirty.append(row + [""])  # 完全重复
    if random.random() < 0.10:
        row[4] = f" {row[4]} "
    if random.random() < 0.08:
        row[5] = random.choice([-3, 0, 999])
    if random.random() < 0.09:
        row[6] = f"¥{row[6]}"
    if random.random() < 0.06:
        row[7] = f"{int(row[7] * 100)}%"
    if random.random() < 0.08:
        row[8] = ""
    if random.random() < 0.06:
        row[1] = date.fromisoformat(row[1]).strftime("%Y/%m/%d")
    if random.random() < 0.05:
        row[4] = "  " + row[4] + "  "
    dirty.append(row + [random.choice(["", "加急", " 老客户 ", "退货"])])
write_csv("retail_sales_dirty.csv",
          ["order_id", "order_date", "store_id", "product_id", "channel", "units",
           "unit_price", "discount", "revenue", "cost", "customer_type", "associate", "备注"],
          dirty)

add_industry(
    "retail", "零售门店", "零售",
    [
        {"file": "retail_sales.csv", "role": "fact", "rows": len(retail_rows),
         "keys": ["store_id", "product_id"]},
        {"file": "retail_stores.csv", "role": "dimension", "rows": len(stores),
         "key": "store_id"},
        {"file": "retail_products.csv", "role": "dimension", "rows": len(products),
         "key": "product_id"},
        {"file": "retail_sales_dirty.csv", "role": "dirty", "rows": len(dirty)},
    ],
    "门店/电商/社群三渠道零售订单，含门店、商品维表与脏数据版本。",
    ["区域×渠道销售透视", "门店坪效/客单价", "商品毛利贡献", "清洗后异常订单复盘"],
)

# ---------------------------------------------------------------- 医疗运营
departments = [
    ["D01", "心内科", 5, 48, "CC-301"],
    ["D02", "呼吸科", 6, 36, "CC-302"],
    ["D03", "骨科", 7, 42, "CC-303"],
    ["D04", "神经内科", 8, 30, "CC-304"],
    ["D05", "儿科", 4, 40, "CC-305"],
    ["D06", "肿瘤科", 9, 32, "CC-306"],
    ["D07", "急诊科", 1, 24, "CC-307"],
]
write_csv("healthcare_departments.csv",
          ["department_id", "department_name", "floor", "beds", "cost_center"], departments)

encounters = []
for i in range(1, 641):
    dep = random.choices(departments, [16, 14, 15, 12, 12, 14, 17])[0]
    age = max(1, min(92, int(random.gauss(52, 19))))
    los = random.randint(1, 7)
    if dep[1] in {"心内科", "肿瘤科", "神经内科"}:
        los += random.randint(2, 9)
    base = {"心内科": 2100, "呼吸科": 1500, "骨科": 2600, "神经内科": 2200,
            "儿科": 1100, "肿瘤科": 3800, "急诊科": 900}[dep[1]]
    cost = round(base * los * random.uniform(0.8, 1.25) * (1 + age / 180), 2)
    readmit = random.random() < (0.06 + age / 900 + (0.04 if dep[1] == "肿瘤科" else 0))
    mortality = random.random() < (0.006 + age / 2600 + (0.02 if dep[1] == "急诊科" else 0))
    d = date(2025, 1, 1) + timedelta(days=random.randint(0, 364))
    encounters.append([
        f"E{i:06d}", f"PT{i % 420:04d}", d.isoformat(),
        (d + timedelta(days=los)).isoformat(), dep[0], age,
        random.choices(["男", "女"], [0.52, 0.48])[0],
        random.choice(["医保", "自费", "商保"]), los, cost,
        1 if readmit else 0, 1 if mortality else 0,
        round(random.uniform(3.2, 5.0), 1),
    ])
write_csv("healthcare_encounters.csv",
          ["encounter_id", "patient_id", "admit_date", "discharge_date", "department_id",
           "age", "gender", "insurance", "los_days", "total_cost", "readmitted_30d",
           "mortality", "satisfaction"],
          encounters)

add_industry(
    "healthcare", "医院运营", "医药",
    [
        {"file": "healthcare_encounters.csv", "role": "fact", "rows": len(encounters),
         "keys": ["department_id"]},
        {"file": "healthcare_departments.csv", "role": "dimension", "rows": len(departments),
         "key": "department_id"},
    ],
    "640 次住院就诊记录，含科室维表、住院日、费用、再入院与满意度。",
    ["科室平均住院日/费用", "年龄与再入院风险", "医保类型差异", "满意度分布"],
)

# ---------------------------------------------------------------- SaaS
plans = [
    ["PL01", "Starter", 99, 5, "入门"],
    ["PL02", "Growth", 299, 20, "成长"],
    ["PL03", "Scale", 899, 80, "规模"],
    ["PL04", "Enterprise", 2499, 300, "企业"],
    ["PL05", "Enterprise+", 4999, 1000, "企业"],
]
write_csv("saas_plans.csv",
          ["plan_id", "plan_name", "monthly_price", "max_seats", "tier"], plans)

subs = []
accounts = []
for i in range(1, 81):
    plan = random.choices(plans, [22, 30, 24, 16, 8])[0]
    accounts.append([f"A{i:04d}", plan, random.choice(["华东", "华北", "华南", "西部"]),
                     random.choice(["直销", "伙伴", "线上"])])
for account_id, plan, region, channel in accounts:
    churn_month = random.randint(4, 13) if random.random() < 0.22 else 13
    for month in range(1, 13):
        if month > churn_month:
            break
        seats = random.randint(1, plan[3])
        discount = random.choices([0.0, 0.05, 0.1, 0.15], [0.45, 0.25, 0.2, 0.1])[0]
        mrr = round(plan[2] * seats * (1 - discount), 2)
        active = 1 if random.random() > 0.03 else 0
        tickets = max(0, int(random.gauss(2.8, 2.0)))
        subs.append([
            account_id, f"2025-{month:02d}", plan[0], seats, mrr, active,
            tickets, 1 if month == churn_month else 0, channel, region,
            round(random.uniform(3.0, 5.0), 1),
        ])
write_csv("saas_subscriptions.csv",
          ["account_id", "month", "plan_id", "seats", "mrr", "active",
           "support_tickets", "churned", "channel", "region", "csat"], subs)

add_industry(
    "saas", "SaaS 订阅", "互联网",
    [
        {"file": "saas_subscriptions.csv", "role": "fact", "rows": len(subs),
         "keys": ["plan_id"]},
        {"file": "saas_plans.csv", "role": "dimension", "rows": len(plans),
         "key": "plan_id"},
    ],
    "80 个企业客户 12 个月订阅明细，含套餐、席位、MRR、流失与工单。",
    ["MRR 月度趋势", "套餐/区域流失对比", "工单数与满意度", "席位扩张与降价"],
)

# ---------------------------------------------------------------- 制造
lines = [
    ["L01", "SMT-1 线", "苏州一厂", 1200, 2018],
    ["L02", "SMT-2 线", "苏州一厂", 1100, 2019],
    ["L03", "组装-1 线", "苏州二厂", 800, 2020],
    ["L04", "组装-2 线", "苏州二厂", 760, 2021],
    ["L05", "包装-1 线", "昆山厂", 1500, 2022],
]
write_csv("manufacturing_lines.csv",
          ["line_id", "line_name", "plant", "capacity_per_hour", "commissioned_year"], lines)

operators = []
for i in range(1, 13):
    operators.append([f"OP{i:03d}", random.choice(["早班", "中班", "夜班"]),
                      random.choice(["初级", "中级", "高级"]),
                      random.choice(["苏州一厂", "苏州二厂", "昆山厂"])])
write_csv("manufacturing_operators.csv",
          ["operator_id", "shift", "skill_level", "plant"], operators)

batches = []
for i in range(1, 561):
    line = random.choices(lines, [24, 22, 20, 18, 16])[0]
    op = random.choice(operators)
    units = random.randint(700, 2600)
    base_rate = {"L01": 0.012, "L02": 0.015, "L03": 0.021, "L04": 0.018, "L05": 0.010}[line[0]]
    defects = max(0, int(units * base_rate * random.uniform(0.5, 2.0)))
    downtime = max(0, int(random.gauss(18, 12)))
    temp = round(random.gauss(24.5, 2.0), 1)
    pressure = round(random.gauss(5.0, 0.35), 2)
    energy = round(units * random.uniform(0.08, 0.16), 1)
    d = date(2025, 1, 1) + timedelta(days=random.randint(0, 364))
    batches.append([
        f"B{i:06d}", d.isoformat(), line[0], random.choice(["控制板", "传感器", "电源模块"]),
        op[0], op[1], units, defects, round(defects / units * 100, 2), downtime,
        temp, pressure, energy,
    ])
write_csv("manufacturing_batches.csv",
          ["batch_id", "production_date", "line_id", "product", "operator_id", "shift",
           "units_produced", "defects", "defect_rate_pct", "downtime_min",
           "temperature_c", "pressure_bar", "energy_kwh"],
          batches)

add_industry(
    "manufacturing", "制造质量", "制造",
    [
        {"file": "manufacturing_batches.csv", "role": "fact", "rows": len(batches),
         "keys": ["line_id", "operator_id"]},
        {"file": "manufacturing_lines.csv", "role": "dimension", "rows": len(lines),
         "key": "line_id"},
        {"file": "manufacturing_operators.csv", "role": "dimension", "rows": len(operators),
         "key": "operator_id"},
    ],
    "560 个生产批次，含产线、操作员、良率、停机、温度压力与能耗。",
    ["产线缺陷率对比", "班次/技能与质量", "停机与能耗", "温压异常批次"],
)

# ---------------------------------------------------------------- 财务
accounts = [
    ["AC01", "云服务收入", "收入", "产品部", "王宁"],
    ["AC02", "软件订阅收入", "收入", "销售部", "李然"],
    ["AC03", "实施服务收入", "收入", "交付部", "赵婷"],
    ["AC04", "人力成本", "成本", "人力部", "陈晨"],
    ["AC05", "云资源成本", "成本", "技术部", "周航"],
    ["AC06", "市场投放", "费用", "市场部", "孙浩"],
    ["AC07", "差旅与招待", "费用", "销售部", "李然"],
    ["AC08", "研发外包", "成本", "研发部", "吴桐"],
    ["AC09", "办公与租赁", "费用", "行政部", "郑欣"],
    ["AC10", "其他收入", "收入", "财务部", "何静"],
]
write_csv("finance_accounts.csv",
          ["account_id", "account_name", "account_type", "department", "budget_owner"],
          accounts)

transactions = []
for i in range(1, 901):
    acct = random.choices(accounts, [16, 15, 10, 14, 12, 10, 8, 8, 4, 3])[0]
    d = date(2025, 1, 1) + timedelta(days=random.randint(0, 364))
    amount = round(random.gauss(180000 if acct[2] == "收入" else 90000, 60000), 2)
    amount = max(1200, amount)
    budget = round(max(1500, amount * random.uniform(0.75, 1.3)), 2)
    transactions.append([
        f"T{i:06d}", d.isoformat(), acct[0], acct[3], acct[2],
        random.choice(["订阅", "项目", "采购", "投放", "薪酬", "其他"]),
        amount, budget, "CNY", random.choices(["已入账", "待审核", "已冲销"], [0.9, 0.08, 0.02])[0],
        f"CC-{random.randint(1, 6):02d}",
    ])
write_csv("finance_transactions.csv",
          ["txn_id", "txn_date", "account_id", "department", "account_type", "category",
           "amount", "budget_amount", "currency", "status", "cost_center"], transactions)

add_industry(
    "finance", "财务经营", "财务",
    [
        {"file": "finance_transactions.csv", "role": "fact", "rows": len(transactions),
         "keys": ["account_id"]},
        {"file": "finance_accounts.csv", "role": "dimension", "rows": len(accounts),
         "key": "account_id"},
    ],
    "900 笔收入/成本/费用流水，含科目维表、预算、币种与状态。",
    ["部门收入成本", "预算执行率", "费用结构", "异常大额交易"],
)

# ---------------------------------------------------------------- 营销
campaigns = [
    ["C01", "春季上新", "拉新", "2025-03-01", "2025-04-15", "林悦"],
    ["C02", "618 预热", "GMV", "2025-05-15", "2025-06-18", "周深"],
    ["C03", "暑期亲子", "拉新", "2025-07-01", "2025-08-20", "陈可"],
    ["C04", "会员日", "复购", "2025-09-01", "2025-09-30", "林悦"],
    ["C05", "双十一", "GMV", "2025-10-20", "2025-11-11", "周深"],
    ["C06", "年终回馈", "复购", "2025-12-01", "2025-12-31", "陈可"],
    ["C07", "搜索品牌词", "拉新", "2025-01-01", "2025-12-31", "赵一"],
    ["C08", "信息流种草", "拉新", "2025-01-01", "2025-12-31", "赵一"],
    ["C09", "私域社群", "复购", "2025-01-01", "2025-12-31", "孙禾"],
    ["C10", "联名合作", "品牌", "2025-04-01", "2025-05-31", "林悦"],
    ["C11", "老客召回", "复购", "2025-08-01", "2025-09-15", "孙禾"],
    ["C12", "内容直播", "GMV", "2025-11-01", "2025-12-15", "周深"],
]
write_csv("marketing_campaigns.csv",
          ["campaign_id", "campaign_name", "objective", "start_date", "end_date", "owner"],
          campaigns)

marketing = []
for i in range(1, 366):
    camp = random.choice(campaigns)
    channel = {"C07": "搜索", "C08": "信息流", "C09": "私域", "C10": "合作", "C12": "直播"}.get(camp[0], random.choice(["搜索", "信息流", "社交"]))
    imp = random.randint(6000, 90000)
    ctr = random.uniform(0.012, 0.048)
    clicks = max(1, int(imp * ctr))
    leads = max(1, int(clicks * random.uniform(0.04, 0.14)))
    orders = max(0, int(leads * random.uniform(0.10, 0.32)))
    spend = round(imp / 1000 * random.uniform(18, 42), 2)
    revenue = round(orders * random.uniform(89, 399), 2)
    d = date(2025, 1, 1) + timedelta(days=i - 1)
    marketing.append([
        d.isoformat(), camp[0], channel, imp, clicks, leads, orders, spend, revenue,
    ])
write_csv("marketing_daily.csv",
          ["date", "campaign_id", "channel", "impressions", "clicks", "leads",
           "orders", "spend", "revenue"], marketing)

add_industry(
    "marketing", "营销归因", "互联网",
    [
        {"file": "marketing_daily.csv", "role": "fact", "rows": len(marketing),
         "keys": ["campaign_id"]},
        {"file": "marketing_campaigns.csv", "role": "dimension", "rows": len(campaigns),
         "key": "campaign_id"},
    ],
    "365 天渠道投放数据，含活动维表、曝光点击、线索订单与投产比。",
    ["渠道 ROI", "活动转化漏斗", "月度投放趋势", "预算再分配"],
)

# ---------------------------------------------------------------- 元数据
meta = {
    "version": 1,
    "seed": 20251201,
    "notice": "全部为合成数据，不含真实个人或企业信息；仅用于演示与测试。",
    "industries": INDUSTRIES,
}
(OUT / "industry_pack.json").write_text(
    json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
)
print(f"industry_pack.json  {len(INDUSTRIES)} industries")
