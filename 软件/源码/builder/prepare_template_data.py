"""Prepare the CSV sources used by the native Excel template.

The workbook is intentionally built from external CSV files: Power Query
connections created through Excel COM hang when the source is a workbook
table, so the template ships a small `data/` folder next to the .xlsm.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = ROOT.parent.parent
SOURCE_DATA = PROJECT_ROOT / "数据" / "样例数据"
sys.path.insert(0, str(ROOT))

from engine.cleaning import apply_cleaning, auto_config  # noqa: E402
from engine.optimize import catalog  # noqa: E402

OUT = ROOT / "app" / "static" / "template" / "data"
OUT.mkdir(parents=True, exist_ok=True)


def main() -> None:
    sales = pd.read_csv(SOURCE_DATA / "business_sales.csv", encoding="utf-8-sig")
    regions = sorted(sales["region"].dropna().unique().tolist())
    products = sorted(sales["product"].dropna().unique().tolist())
    region_ids = {name: f"R{i + 1:02d}" for i, name in enumerate(regions)}
    product_ids = {name: f"P{i + 1:02d}" for i, name in enumerate(products)}

    sales.insert(2, "region_id", sales["region"].map(region_ids))
    sales.insert(5, "product_id", sales["product"].map(product_ids))
    sales.to_csv(OUT / "sales.csv", index=False, encoding="utf-8-sig")

    managers = ["陈晨", "李敏", "王磊", "赵悦"]
    pd.DataFrame({
        "region_id": [region_ids[r] for r in regions],
        "region_name": regions,
        "manager": [managers[i % len(managers)] for i in range(len(regions))],
    }).to_csv(OUT / "region.csv", index=False, encoding="utf-8-sig")

    cats = sales.groupby("product", as_index=False)["category"].first()
    pd.DataFrame({
        "product_id": [product_ids[p] for p in products],
        "product_name": products,
        "category": [cats.loc[cats["product"] == p, "category"].iloc[0] for p in products],
    }).to_csv(OUT / "product.csv", index=False, encoding="utf-8-sig")

    # Dashboard summaries (static values, used as native chart sources).
    region = (sales.groupby("region", as_index=False)
              .agg(revenue=("revenue", "sum"), profit=("revenue", "sum"), orders=("order_id", "nunique")))
    region["profit"] = sales.groupby("region")["revenue"].sum() - sales.groupby("region")["cost"].sum()
    region = region.sort_values("revenue", ascending=False)
    region.to_csv(OUT / "chart_region.csv", index=False, encoding="utf-8-sig")

    channel = (sales.groupby("channel", as_index=False)
               .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
               .sort_values("revenue", ascending=False))
    channel.to_csv(OUT / "chart_channel.csv", index=False, encoding="utf-8-sig")

    sales["order_date"] = pd.to_datetime(sales["order_date"])
    sales["month"] = sales["order_date"].dt.to_period("M").astype(str)
    month = (sales.groupby("month", as_index=False)
             .agg(revenue=("revenue", "sum"), cost=("cost", "sum")))
    month["profit"] = month["revenue"] - month["cost"]
    month.to_csv(OUT / "chart_month.csv", index=False, encoding="utf-8-sig")

    # Cleaning demo (dirty sample -> conservative auto config).
    dirty = pd.read_csv(SOURCE_DATA / "business_sales_dirty.csv", encoding="utf-8-sig")
    cfg = auto_config(dirty)
    cleaned, log, stats = apply_cleaning(dirty, cfg)
    cleaned.head(120).to_csv(OUT / "clean_demo.csv", index=False, encoding="utf-8-sig")
    (OUT / "clean_demo_meta.json").write_text(json.dumps({
        "before": int(len(dirty)), "after": int(len(cleaned)),
        "missing": int(dirty.isna().sum().sum()),
        "duplicates": int(dirty.duplicated().sum()),
        "log": log, "stats": stats, "config": cfg,
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    prod = next(m for m in catalog()["models"] if m["id"] == "production")["params"][0]["default"]
    (OUT / "optimize_production.json").write_text(json.dumps(prod, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"template data -> {OUT}")
    for f in sorted(OUT.glob("*")):
        print(f"  {f.name:28s} {f.stat().st_size:>9,d} bytes")


if __name__ == "__main__":
    main()
