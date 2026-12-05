"""生成三套行业演示数据（固定随机种子，可重复）。

运行：python samples/generate_samples.py
输出：samples/data/*.csv
"""
from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "data"
OUT.mkdir(parents=True, exist_ok=True)
random.seed(20251130)


def money(x: float) -> float:
    return round(x + random.uniform(-0.02, 0.02) * max(1.0, x), 2)


def write_csv(name: str, headers: list[str], rows: list[list]) -> None:
    path = OUT / name
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)
    print(f"{path}  {len(rows)} rows")


# ---------------------------------------------------------------- 商业销售
business_headers = [
    "order_id", "order_date", "region", "city", "category", "product",
    "channel", "customer_type", "qty", "unit_price", "discount",
    "revenue", "cost", "salesperson",
]
regions = {
    "华东": ["上海", "杭州", "南京", "苏州"],
    "华北": ["北京", "天津", "石家庄"],
    "华南": ["广州", "深圳", "东莞"],
    "西南": ["成都", "重庆", "昆明"],
}
categories = {
    "办公用品": [("A4复印纸", 32), ("中性笔", 6), ("文件柜", 680)],
    "数码设备": [("无线耳机", 399), ("机械键盘", 459), ("显示器", 1299)],
    "家居生活": [("台灯", 189), ("收纳箱", 79), ("空气炸锅", 399)],
}
channels = ["线上", "线下", "经销商"]
channel_p = [0.55, 0.30, 0.15]
salespeople = ["陈晨", "李敏", "王磊", "赵悦", "周宁", "孙浩"]
rows = []
for i in range(1, 361):
    region = random.choices(list(regions), [0.38, 0.27, 0.22, 0.13])[0]
    city = random.choice(regions[region])
    cat = random.choices(list(categories), [0.36, 0.40, 0.24])[0]
    product, base_price = random.choice(categories[cat])
    channel = random.choices(channels, channel_p)[0]
    customer_type = random.choices(["新客", "老客"], [0.62, 0.38])[0]
    qty = random.randint(1, 8)
    if channel == "经销商":
        qty = random.randint(8, 40)
    price = round(base_price * random.uniform(0.92, 1.08), 2)
    discount = random.choices([0.0, 0.05, 0.10, 0.15], [0.46, 0.26, 0.20, 0.08])[0]
    revenue = money(qty * price * (1 - discount))
    cost = money(qty * price * random.uniform(0.52, 0.72))
    d = date(2025, 1, 1) + timedelta(days=random.randint(0, 180))
    rows.append([
        f"SO{i:05d}", d.isoformat(), region, city, cat, product,
        channel, customer_type, qty, price, discount, revenue, cost,
        random.choice(salespeople),
    ])
write_csv("business_sales.csv", business_headers, rows)

# 脏数据版本：重复、空白、日期格式混杂、文本数字、异常值
dirty_headers = business_headers + ["备注"]
dirty = []
for r in rows[:300]:
    rr = list(r)
    if random.random() < 0.05:
        dirty.append(rr + [""])  # 完全重复
    if random.random() < 0.08:
        rr[2] = " " + rr[2] + " "
    if random.random() < 0.05:
        rr[9] = f"{rr[9]}元"
    if random.random() < 0.04:
        rr[8] = random.choice([-2, 0, 999])
    if random.random() < 0.06:
        d = date.fromisoformat(rr[1])
        rr[1] = d.strftime("%Y/%m/%d")
    if random.random() < 0.04:
        rr[11] = ""
    dirty.append(rr + [random.choice(["", "加急", " 老客户 ", "退货"])])
write_csv("business_sales_dirty.csv", dirty_headers, dirty)

# ---------------------------------------------------------------- 医药临床
medical_headers = [
    "patient_id", "hospital", "age", "gender", "bmi", "smoking",
    "treatment", "baseline_score", "week4_score", "change_score",
    "adverse_event", "cost", "followup_days", "event", "survival_days",
]
hospitals = ["华山医院", "瑞金医院", "中山医院", "仁济医院"]
med = []
for i in range(1, 221):
    age = random.randint(28, 78)
    gender = random.choices(["男", "女"], [0.52, 0.48])[0]
    bmi = round(random.gauss(24.2, 3.1), 1)
    smoking = random.choices(["是", "否"], [0.28, 0.72])[0]
    treatment = random.choice(["试验组", "对照组"])
    baseline = round(random.gauss(62, 9), 1)
    effect = random.gauss(10.5 if treatment == "试验组" else 5.2, 6.0)
    week4 = round(max(0, min(100, baseline + effect)), 1)
    change = round(week4 - baseline, 1)
    ae = random.choices(["无", "轻度", "中度", "重度"], [0.64, 0.22, 0.11, 0.03])[0]
    cost = round(random.gauss(18600 if treatment == "试验组" else 15200, 4200), 1)
    follow = random.randint(30, 180)
    event = 1 if random.random() < (0.18 if treatment == "试验组" else 0.27) else 0
    surv = random.randint(20, 190) if event else follow + random.randint(0, 120)
    med.append([
        f"P{i:04d}", random.choice(hospitals), age, gender, bmi, smoking,
        treatment, baseline, week4, change, ae, cost, follow, event, surv,
    ])
write_csv("medical_clinical.csv", medical_headers, med)

# ---------------------------------------------------------------- 互联网漏斗
internet_headers = [
    "user_id", "dt", "channel", "device", "region", "ab_group",
    "impressions", "clicks", "signups", "activations", "retained_7d",
    "session_minutes", "revenue",
]
internet = []
for i in range(1, 501):
    channel = random.choices(["搜索", "社交", "信息流", "自然流量"], [0.3, 0.26, 0.3, 0.14])[0]
    device = random.choices(["iOS", "Android", "PC"], [0.34, 0.46, 0.20])[0]
    region = random.choices(["一线", "新一线", "二线", "三线及以下"], [0.22, 0.28, 0.28, 0.22])[0]
    ab = random.choice(["control", "treatment"])
    imp = random.randint(200, 3200)
    ctr = random.uniform(0.018, 0.075) * (1.18 if ab == "treatment" else 1.0)
    clicks = max(1, int(imp * ctr))
    sign_rate = random.uniform(0.08, 0.20) * (1.10 if ab == "treatment" else 1.0)
    signups = max(1, int(clicks * sign_rate))
    act_rate = random.uniform(0.45, 0.72)
    activations = max(1, int(signups * act_rate))
    retained = max(0, int(activations * random.uniform(0.28, 0.55)))
    minutes = round(random.gauss(9.5, 4.2), 1)
    revenue = money(activations * random.uniform(18, 65))
    d = date(2025, 3, 1) + timedelta(days=random.randint(0, 120))
    internet.append([
        f"U{i:05d}", d.isoformat(), channel, device, region, ab,
        imp, clicks, signups, activations, retained, minutes, revenue,
    ])
write_csv("internet_funnel.csv", internet_headers, internet)
print("done")
