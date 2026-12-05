"""DataForge 回归测试：导入、清洗、透视、统计、优化、多表模型、导出、Flask API。"""
from __future__ import annotations

import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import pandas as pd

from engine.cleaning import apply_cleaning, auto_config
from engine.connectors import delete_connection, run_connection, save_connection
from engine.docs import ask_document, delete_document, load_document, save_document
from engine.export import export_report
from engine.io_utils import read_table
from engine.mapping import apply_mapping, infer_mapping
from engine.metrics import (delete_metric, evaluate, evaluate_all, save_metric)
from engine.modeling import infer_relationships, join_tables
from engine.optimize import run_optimize
from engine.pivot import build_pivot
from engine.profile import profile
from engine.quality import run_quality, suggest_rules
from engine.scenarios import (compare_snapshot, delete_snapshot, restore_snapshot,
                              save_snapshot)
from engine.security import (mask_dataframe, scan_pii, update_security)
from engine.stats import run_stats
from engine.store import delete_dataset, save_dataset


class TestImportAndProfile(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.dirty_path = ROOT / "samples" / "data" / "business_sales_dirty.csv"
        cls.df, cls.meta = read_table(cls.dirty_path)

    def test_import_shape(self):
        self.assertEqual(len(self.df), 317)
        self.assertGreaterEqual(len(self.df.columns), 14)
        self.assertTrue(self.meta.get("filename"))

    def test_profile(self):
        p = profile(self.df)
        self.assertGreaterEqual(p["quality_score"], 0)
        self.assertLessEqual(p["quality_score"], 100)
        self.assertTrue(p["columns"])
        self.assertIn("issues", p)
        self.assertIn("suggestions", p)


class TestCleaning(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df, _ = read_table(ROOT / "samples" / "data" / "business_sales_dirty.csv")

    def test_auto_config_converts_unit_price(self):
        cfg = auto_config(self.df)
        self.assertEqual(cfg.get("type_convert", {}).get("unit_price"), "numeric")
        cleaned, log, stats = apply_cleaning(self.df, cfg)
        self.assertEqual(len(cleaned), 314)
        self.assertLessEqual(len(cleaned), len(self.df))
        self.assertGreaterEqual(stats["rows_removed"], 3)
        self.assertTrue(any("类型转换" in str(x.get("step", "")) for x in log))

    def test_explicit_type_and_drop(self):
        cfg = {
            "normalize_headers": True,
            "trim_text": True,
            "empty_to_nan": True,
            "drop_empty_rows": True,
            "drop_empty_cols": True,
            "drop_duplicates": True,
            "type_convert": {"unit_price": "numeric"},
            "filter": [{"column": "qty", "op": ">", "value": 0}],
        }
        cleaned, _, stats = apply_cleaning(self.df, cfg)
        self.assertGreater(len(cleaned), 0)
        self.assertTrue(pd.api.types.is_numeric_dtype(cleaned["unit_price"]))
        self.assertTrue((cleaned["qty"] > 0).all())
        self.assertIn("rows_before", stats)
        self.assertIn("rows_after", stats)


class TestPivotStats(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df, _ = read_table(ROOT / "samples" / "data" / "business_sales.csv")

    def test_pivot(self):
        out = build_pivot(self.df, rows=["region"], cols=["channel"],
                          values=["revenue"], aggfunc="sum", margins=True)
        table = out["table"]
        self.assertGreaterEqual(len(table["rows"]), 5)
        self.assertGreaterEqual(len(table["columns"]), 5)
        self.assertEqual(out["pivot_frame"].shape[0], 5)
        self.assertTrue(out["metrics"])
        self.assertTrue(out["table"]["rows"])

    def test_descriptive(self):
        out = run_stats(self.df, "descriptive", {"columns": ["revenue", "qty"]})
        self.assertEqual(out["method"], "descriptive")
        self.assertTrue(out["metrics"])
        self.assertTrue(out["tables"])

    def test_t_two(self):
        med, _ = read_table(ROOT / "samples" / "data" / "medical_clinical.csv")
        out = run_stats(med, "t_two", {"column": "age", "group": "treatment"})
        self.assertEqual(out["method"], "t_two")
        self.assertTrue(out["metrics"])

    def test_regression(self):
        out = run_stats(self.df, "regression", {"y": "revenue", "xs": ["qty", "cost"]})
        self.assertEqual(out["method"], "regression")
        self.assertGreaterEqual(len(out["tables"]), 2)


class TestOptimize(unittest.TestCase):
    def test_production_lp(self):
        params = {
            "data": {
                "products": [
                    {"name": "A", "profit": 40, "labor": 2, "material": 3, "demand": 60},
                    {"name": "B", "profit": 30, "labor": 1, "material": 4, "demand": 80},
                    {"name": "C", "profit": 55, "labor": 3, "material": 2, "demand": 40},
                ],
                "labor_available": 180,
                "material_available": 240,
            }
        }
        out = run_optimize("production", params)
        profit = next(m["value"] for m in out["metrics"] if m["label"] == "最大利润")
        self.assertAlmostEqual(float(profit), 3680.0, places=6)
        plan = out["tables"][0]
        quantities = {row[0]: row[1] for row in plan["rows"]}
        self.assertAlmostEqual(quantities["A"], 16, places=6)
        self.assertAlmostEqual(quantities["B"], 28, places=6)
        self.assertAlmostEqual(quantities["C"], 40, places=6)


class TestModelAndExport(unittest.TestCase):
    def _tables(self):
        return {
            "sales": pd.DataFrame({
                "order_id": ["S1", "S2", "S3"],
                "region_id": ["R1", "R2", "R1"],
                "revenue": [100.0, 200.0, 150.0],
            }),
            "region": pd.DataFrame({
                "region_id": ["R1", "R2"],
                "region_name": ["华东", "华北"],
            }),
        }

    def test_join(self):
        joined, logs = join_tables(
            self._tables(),
            [{"left_table": "sales", "left_col": "region_id",
              "right_table": "region", "right_col": "region_id", "how": "left"}],
            base="sales",
        )
        self.assertEqual(len(joined), 3)
        self.assertIn("region_name", joined.columns)
        self.assertTrue(logs)
        self.assertEqual(logs[0]["matched_keys"], 2)
        self.assertEqual(logs[0]["rows_after"], 3)

    def test_export(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "report.xlsx"
            out = export_report(
                path,
                title="回归测试报告",
                dataset_name="sales",
                profile=profile(self._tables()["sales"]),
                preview=self._tables()["sales"],
                notes=["自动生成"],
            )
            self.assertTrue(Path(out).exists())
            self.assertGreater(Path(out).stat().st_size, 5_000)


class TestFolderAndDocs(unittest.TestCase):
    def test_infer_relationships(self):
        tables = TestModelAndExport()._tables()
        rels, base = infer_relationships(tables)
        self.assertEqual(base, "sales")
        self.assertEqual(len(rels), 1)
        self.assertEqual(rels[0]["left_col"], "region_id")
        self.assertEqual(rels[0]["right_table"], "region")

    def test_local_document_qa(self):
        rec = save_document(
            "# 经营简报\n\n本月销售额 120 万元，同比增长 12%。\n\n风险：退货率上升。".encode("utf-8"),
            "folder_test.md",
        )
        try:
            loaded = load_document(rec["id"])
            self.assertTrue(loaded)
            self.assertIn("120 万元", loaded["text"])
            answer = ask_document(loaded, "本月销售额和风险是什么？")
            self.assertEqual(answer["mode"], "local")
            self.assertIn("120", answer["answer"])
            self.assertTrue(answer["sources"])
        finally:
            delete_document(rec["id"])

    def test_missing_document_is_handled(self):
        self.assertIsNone(load_document("missing_document"))
        from app.server import app
        client = app.test_client()
        r = client.get("/api/doc/missing_document")
        self.assertEqual(r.status_code, 400)
        r = client.post("/api/doc/ask", json={"doc_id": "missing_document", "question": "?"})
        self.assertEqual(r.status_code, 400)

    def test_folder_scan_and_auto_model(self):
        from app.server import app
        client = app.test_client()
        temp = Path(tempfile.mkdtemp(prefix="df_folder_"))
        try:
            for name in ("sales.csv", "region.csv", "product.csv"):
                shutil.copy(ROOT / "app" / "static" / "template" / "data" / name, temp / name)
            r = client.post("/api/settings", json={"work_path": str(temp)})
            self.assertEqual(r.status_code, 200)
            r = client.post("/api/folder/scan", json={"path": str(temp)})
            payload = r.get_json()
            self.assertEqual(r.status_code, 200)
            self.assertEqual(len(payload["tables"]), 3)
            self.assertGreaterEqual(len(payload["relationships"]), 2)
            tables = [{"id": t["id"], "name": t["name"]} for t in payload["tables"]]
            r = client.post("/api/model/auto", json={"tables": tables, "name": "测试模型"})
            model = r.get_json()
            self.assertEqual(r.status_code, 200)
            self.assertEqual(model["dataset"]["rows"], 360)
            self.assertGreaterEqual(len(model["model"]["relationships"]), 2)
        finally:
            client.post("/api/settings", json={"work_path": ""})
            shutil.rmtree(temp, ignore_errors=True)


class TestP0Core(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df, _ = read_table(ROOT / "samples" / "data" / "business_sales.csv")
        cls.sales_path = ROOT / "samples" / "data" / "business_sales.csv"

    def test_connection_read_and_cleanup(self):
        item = save_connection({
            "name": "P0 unittest connection",
            "type": "csv",
            "config": {"path": str(self.sales_path), "header_row": 1, "limit": 50},
        })
        try:
            out = run_connection(item["id"])
            self.assertEqual(len(out), 50)
            self.assertIn("revenue", out.columns)
        finally:
            delete_connection(item["id"])

    def test_mapping_infer_and_apply(self):
        inferred = infer_mapping(self.df)
        self.assertEqual(len(inferred["rules"]), 14)
        mapped, report = apply_mapping(self.df, inferred["rules"])
        self.assertEqual(len(mapped), 360)
        self.assertEqual(len(mapped.columns), 14)
        self.assertEqual(report["missing_sources"], [])

    def test_quality_rules(self):
        rules = suggest_rules(self.df)
        self.assertGreaterEqual(len(rules), 4)
        result = run_quality(self.df, rules)
        self.assertGreaterEqual(result["score"], 90)
        duplicate_df = pd.DataFrame({"id": ["A", "A"], "amount": [1, 2]})
        bad = run_quality(duplicate_df, [{"column": "id", "type": "unique", "severity": "high"}])
        self.assertEqual(bad["failed"], 1)
        self.assertEqual(bad["score"], 0.0)


class TestP1SemanticAndScenarios(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df, _ = read_table(ROOT / "samples" / "data" / "business_sales.csv")

    def test_metric_values(self):
        results = {r["id"]: r for r in evaluate_all(self.df, ["total_sales", "gross_margin", "order_count"])}
        self.assertAlmostEqual(results["total_sales"]["value"], 1189877.38, places=2)
        self.assertAlmostEqual(results["gross_margin"]["value"], 0.34537, places=4)
        self.assertEqual(results["order_count"]["value"], 360)

    def test_custom_metric_and_guard(self):
        item = save_metric({"name": "测试复购", "formula": "ratio(nunique(order_id), nunique(order_id))",
                            "industry": "sales", "unit": "%", "format": "percent"})
        try:
            result = evaluate(self.df, item)
            self.assertEqual(result["value"], 1.0)
            with self.assertRaises(ValueError):
                save_metric({"name": "危险", "formula": "__import__('os').system('x')"})
        finally:
            delete_metric(item["id"])

    def test_scenario_roundtrip(self):
        meta = save_dataset(self.df.head(12), "P1 场景测试数据")
        try:
            snap = save_snapshot(meta["id"], "基线", "unit test")
            cmp = compare_snapshot(snap["id"], meta["id"])
            self.assertEqual(cmp["rows_delta"], 0)
            restored = restore_snapshot(snap["id"], "恢复版")
            self.assertEqual(restored["rows"], 12)
            delete_dataset(restored["id"])
            delete_snapshot(snap["id"])
        finally:
            delete_dataset(meta["id"])

    def test_pii_scan_and_mask(self):
        pdf = pd.DataFrame({
            "姓名": ["张三", "李四"],
            "手机": [13812345678, 13900001111],
            "身份证号": [110101199001011234, 310101199202022345],
            "备注": ["正常", "正常"],
        })
        found = scan_pii(pdf)
        self.assertEqual(found["count"], 3)
        kinds = {x["column"]: x["kind"] for x in found["findings"]}
        self.assertEqual(kinds["手机"], "phone")
        self.assertEqual(kinds["身份证号"], "id_card")
        masked, applied = mask_dataframe(pdf)
        self.assertNotIn(13812345678, masked["手机"].astype(str).tolist())
        self.assertEqual(applied["手机"], "phone")

    def test_security_role(self):
        original = "owner"
        try:
            update_security({"role": "viewer"})
            from engine.security import can_write
            self.assertFalse(can_write())
        finally:
            update_security({"role": original})


class TestP1FlaskAPI(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from app.server import app
        cls.client = app.test_client()

    def test_p1_catalog_and_metrics(self):
        r = self.client.get("/api/p1/catalog")
        self.assertEqual(r.status_code, 200)
        body = r.get_json()
        self.assertGreaterEqual(body["metrics"]["builtin_count"], 15)
        self.assertGreaterEqual(len(body["formulas"]), 5)
        r = self.client.post("/api/sample", json={"file": "business_sales.csv"})
        ds = r.get_json()["dataset"]["id"]
        r = self.client.post("/api/metrics/evaluate", json={"dataset_id": ds})
        self.assertEqual(r.status_code, 200)
        self.assertGreaterEqual(len(r.get_json()["metrics"]), 10)

    def test_p1_security_endpoints(self):
        r = self.client.get("/api/security")
        self.assertEqual(r.status_code, 200)
        self.assertIn("role", r.get_json())
        r = self.client.get("/api/security/audit")
        self.assertEqual(r.status_code, 200)
        self.assertIn("entries", r.get_json())


class TestFlaskAPI(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from app.server import app
        cls.app = app
        cls.client = app.test_client()

    def test_health(self):
        r = self.client.get("/api/health")
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.get_json()["ok"])

    def test_catalogs(self):
        r = self.client.get("/api/stats/methods")
        self.assertEqual(r.status_code, 200)
        payload = r.get_json()
        self.assertGreaterEqual(len(payload["methods"]["methods"]), 15)
        r = self.client.get("/api/optimize/models")
        self.assertEqual(r.status_code, 200)
        self.assertGreaterEqual(len(r.get_json()["models"]["models"]), 5)
        r = self.client.get("/api/p0/catalog")
        self.assertEqual(r.status_code, 200)
        p0 = r.get_json()
        self.assertGreaterEqual(len(p0["connections"]), 5)
        self.assertGreaterEqual(len(p0["quality"]["types"]), 5)

    def test_report_templates(self):
        r = self.client.get("/api/report/templates")
        self.assertEqual(r.status_code, 200)
        self.assertGreaterEqual(len(r.get_json()["templates"]), 4)
        r = self.client.post("/api/sample", json={"file": "business_sales.csv"})
        ds = r.get_json()["dataset"]["id"]
        r = self.client.post("/api/report/build",
                             json={"dataset_id": ds, "template_id": "sales"})
        self.assertEqual(r.status_code, 200)
        body = r.get_json()
        self.assertTrue(body["ok"])
        self.assertGreater(body["size"], 50000)
        self.assertIn("download_url", body)

    def test_sample_clean_pivot(self):
        r = self.client.post("/api/sample", json={"file": "business_sales_dirty.csv"})
        payload = r.get_json()
        self.assertEqual(r.status_code, 200)
        ds = payload["dataset"]["id"]
        r = self.client.post("/api/clean/auto", json={"dataset_id": ds})
        cfg = r.get_json()["config"]
        self.assertTrue(cfg)
        r = self.client.post("/api/clean", json={"dataset_id": ds, "config": cfg})
        cleaned = r.get_json()
        self.assertEqual(r.status_code, 200)
        cid = cleaned["dataset"]["id"]
        self.assertEqual(cleaned["dataset"]["rows"], 314)
        r = self.client.post("/api/pivot", json={
            "dataset_id": cid, "rows": ["region"], "cols": ["channel"],
            "values": ["revenue"], "aggfunc": "sum",
        })
        self.assertEqual(r.status_code, 200)
        self.assertTrue(r.get_json()["pivot"]["table"]["rows"])


class TestSamplePack(unittest.TestCase):
    def test_all_ui_samples_exist(self):
        from app.server import SAMPLES
        self.assertGreaterEqual(len(SAMPLES), 11)
        for item in SAMPLES:
            p = ROOT / "samples" / "data" / item["file"]
            self.assertTrue(p.exists(), item["file"])
            self.assertGreater(p.stat().st_size, 100, item["file"])

    def test_retail_pack_endpoint(self):
        from app.server import app
        r = app.test_client().post("/api/sample/pack", json={"pack": "retail"})
        self.assertEqual(r.status_code, 200)
        j = r.get_json()
        self.assertEqual(j["dataset"]["rows"], 720)
        self.assertEqual(len(j["model"]["tables"]), 3)
        self.assertEqual(len(j["model"]["relationships"]), 2)
        ids = [t["id"] for t in j["model"]["tables"]]
        self.assertTrue(all(ids), ids)
        tables = [{"id": t["id"], "name": t["name"]} for t in j["model"]["tables"]]
        r2 = app.test_client().post("/api/model/auto", json={"tables": tables, "name": "retail auto"})
        self.assertEqual(r2.status_code, 200, r2.get_data(as_text=True))
        self.assertEqual(r2.get_json()["dataset"]["rows"], 720)

    def test_industry_pack_relationships(self):
        groups = {
            "retail": (["retail_sales.csv", "retail_stores.csv", "retail_products.csv"], 2),
            "healthcare": (["healthcare_encounters.csv", "healthcare_departments.csv"], 1),
            "saas": (["saas_subscriptions.csv", "saas_plans.csv"], 1),
            "manufacturing": (["manufacturing_batches.csv", "manufacturing_lines.csv",
                               "manufacturing_operators.csv"], 2),
            "finance": (["finance_transactions.csv", "finance_accounts.csv"], 1),
            "marketing": (["marketing_daily.csv", "marketing_campaigns.csv"], 1),
        }
        for label, (files, expected) in groups.items():
            tables = {name: pd.read_csv(ROOT / "samples" / "data" / name) for name in files}
            rels, base = infer_relationships(tables)
            self.assertEqual(len(rels), expected, label)
            self.assertTrue(all(r["match_rate"] >= 0.98 for r in rels), label)
            self.assertIn(base, tables, label)


if __name__ == "__main__":
    unittest.main(verbosity=2)
