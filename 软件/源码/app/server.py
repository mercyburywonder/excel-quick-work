"""Excel 数据工作台本地服务：Flask + 原生前端。"""
from __future__ import annotations

import io
import json
import os
import re
import subprocess
import sys
import traceback
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd
from flask import Flask, jsonify, render_template, request, send_file, send_from_directory

ROOT = Path(os.environ.get("DATAFORGE_ROOT") or Path(__file__).resolve().parent.parent)
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

PROJECT_ROOT = ROOT.parent.parent if ROOT.parent.name == "软件" else ROOT
_SAMPLE_CANDIDATE = PROJECT_ROOT / "数据" / "样例数据"
SAMPLE_DIR = _SAMPLE_CANDIDATE if _SAMPLE_CANDIDATE.exists() else (ROOT / "数据" / "样例数据")

from engine.charts import DEFAULT_THEME, render as render_chart, suggest_charts, theme_from_file
from engine.cleaning import apply_cleaning, auto_config
from engine.connectors import (connection_types, delete_connection, get_connection,
                              list_connections, run_connection, save_connection,
                              test_connection)
from engine.jobs import (delete_job, execute_job, get_job, list_jobs, list_runs,
                         save_job, scheduler as job_scheduler, toggle_job)
from engine.mapping import (apply_mapping, apply_template, delete_mapping_profile,
                            field_types, get_mapping_profile, infer_mapping,
                            list_mapping_profiles, match_template,
                            save_mapping_profile, templates as mapping_templates)
from engine.quality import (catalog as quality_catalog, delete_quality_profile,
                            get_quality_profile, list_quality_profiles,
                            run_quality, save_quality_profile, suggest_rules)
from engine.docs import (DOC_EXTS, ai_status, ask_document, delete_document,
                         list_documents, load_document, save_document,
                         save_document_file)
from engine.export import export_report
from engine.io_utils import (dataframe_to_csv_bytes, list_sheets, read_table,
                             save_upload)
from engine.modeling import (build_sqlite, infer_relationships, join_tables,
                             run_sql, schema)
from engine.optimize import catalog as optimize_catalog, run_optimize
from engine.pivot import build_pivot
from engine.profile import profile as profile_df
from engine.reports import build_report as build_template_report, catalog as report_catalog
from engine.metrics import (FORMULAS as formula_templates, catalog as metrics_catalog,
                            delete_metric, evaluate_all as evaluate_metrics,
                            list_metrics, save_metric)
from engine.scenarios import (compare_snapshot, delete_snapshot, get_snapshot,
                              list_snapshots, preview_snapshot, restore_snapshot,
                              save_snapshot, set_locked)
from engine.security import (can_write, get_security, list_audit, log_event,
                             mask_dataframe, scan_pii, update_security)
from engine.stats import methods_catalog, run_stats
from engine.store import (DATA_DIR, WORKSPACE, delete_dataset, get_meta,
                          list_datasets, load_dataset, load_state, save_dataset,
                          save_state)
from engine.utils import table, to_jsonable

APP_DIR = Path(__file__).resolve().parent
STATIC_DIR = APP_DIR / "static"
UPLOAD_DIR = WORKSPACE / "uploads"
OUTPUT_DIR = WORKSPACE / "exports"
THEME_DIR = STATIC_DIR / "themes"
for d in (UPLOAD_DIR, OUTPUT_DIR, STATIC_DIR / "generated"):
    d.mkdir(parents=True, exist_ok=True)

TABLE_EXTS = {".csv", ".tsv", ".txt", ".xlsx", ".xlsm", ".xls"}
SETTINGS_FILE = WORKSPACE / "settings.json"
MAX_FOLDER_FILES = 200
MAX_FOLDER_BYTES = 300 * 1024 * 1024
DESKTOP = os.environ.get("DATAFORGE_DESKTOP") == "1"
TEMPLATE_FILE = STATIC_DIR / "template" / "Excel数据工作台.xlsm"

app = Flask(__name__, static_folder=str(STATIC_DIR), template_folder=str(APP_DIR / "templates"))
app.config["MAX_CONTENT_LENGTH"] = 120 * 1024 * 1024
app.json.ensure_ascii = False

SAMPLES = [
    {"file": "business_sales.csv", "label": "商业销售（干净）", "industry": "商业",
     "desc": "360 行订单：区域/渠道/品类/数量/收入/成本", "icon": "🛒"},
    {"file": "business_sales_dirty.csv", "label": "商业销售（脏数据）", "industry": "商业",
     "desc": "317 行：重复、空格、日期混杂、文本数字、异常值", "icon": "🧹"},
    {"file": "medical_clinical.csv", "label": "医药临床", "industry": "医药",
     "desc": "220 行：治疗组/年龄/基线/终点/不良事件", "icon": "🩺"},
    {"file": "internet_funnel.csv", "label": "互联网漏斗", "industry": "互联网",
     "desc": "500 行：渠道/曝光/点击/注册/付费/留存", "icon": "🌐"},
    {"file": "retail_sales.csv", "pack": "retail", "files": ["retail_sales.csv", "retail_stores.csv", "retail_products.csv"],
     "label": "零售多表包", "industry": "零售",
     "desc": "720 订单 + 门店/商品维表，一键建关系", "icon": "🏬"},
    {"file": "healthcare_encounters.csv", "pack": "healthcare", "files": ["healthcare_encounters.csv", "healthcare_departments.csv"],
     "label": "医院运营包", "industry": "医药",
     "desc": "640 次就诊 + 科室维表，自动建模", "icon": "🏥"},
    {"file": "saas_subscriptions.csv", "pack": "saas", "files": ["saas_subscriptions.csv", "saas_plans.csv"],
     "label": "SaaS 多表包", "industry": "互联网",
     "desc": "916 条订阅 + 套餐维表，MRR/流失", "icon": "☁️"},
    {"file": "manufacturing_batches.csv", "pack": "manufacturing", "files": ["manufacturing_batches.csv", "manufacturing_lines.csv", "manufacturing_operators.csv"],
     "label": "制造质量包", "industry": "制造",
     "desc": "560 批次 + 产线/操作员，自动建模", "icon": "🏭"},
    {"file": "finance_transactions.csv", "pack": "finance", "files": ["finance_transactions.csv", "finance_accounts.csv"],
     "label": "财务经营包", "industry": "财务",
     "desc": "900 笔流水 + 科目维表，预算执行", "icon": "💹"},
    {"file": "marketing_daily.csv", "pack": "marketing", "files": ["marketing_daily.csv", "marketing_campaigns.csv"],
     "label": "营销归因包", "industry": "互联网",
     "desc": "365 天投放 + 活动维表，渠道 ROI", "icon": "📣"},
    {"file": "retail_sales_dirty.csv", "label": "零售脏数据", "industry": "零售",
     "desc": "280 行：重复/空格/文本价格/异常值", "icon": "🧽"},
]


class ApiError(Exception):
    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message = message
        self.status = status


@app.errorhandler(ApiError)
def handle_api_error(exc: ApiError):
    return jsonify({"ok": False, "error": exc.message}), exc.status


@app.errorhandler(Exception)
def handle_error(exc: Exception):
    traceback.print_exc()
    return jsonify({"ok": False, "error": f"{type(exc).__name__}: {exc}"}), 500


def ok(**kwargs):
    payload = {"ok": True}
    payload.update(kwargs)
    return jsonify(to_jsonable(payload))


def _df(dataset_id: str):
    try:
        return load_dataset(dataset_id)
    except FileNotFoundError:
        raise ApiError("数据集不存在或已过期，请重新导入", 404)


def _theme(name: str | None):
    if not name or name == "default":
        return dict(DEFAULT_THEME)
    return theme_from_file(name, THEME_DIR)


def _payload(dataset_id: str, with_profile: bool = True, preview_rows: int = 80):
    df, meta = _df(dataset_id)
    prof = profile_df(df) if with_profile else None
    payload = {
        "dataset": {
            "id": dataset_id,
            "name": meta.get("name"),
            "rows": int(len(df)),
            "columns": int(df.shape[1]),
            "column_names": [str(c) for c in df.columns],
            "dtypes": {str(c): str(t) for c, t in df.dtypes.items()},
            "created_at": meta.get("created_at"),
            "source": meta.get("meta", {}).get("source"),
            "size": meta.get("meta", {}).get("size"),
            "sheets": meta.get("meta", {}).get("sheets", []),
        },
        "preview": table(df.head(preview_rows), name="数据预览"),
        "columns": [{"name": str(c), "dtype": str(df[c].dtype),
                     "kind": ("numeric" if pd.api.types.is_numeric_dtype(df[c])
                              else "date" if pd.api.types.is_datetime64_any_dtype(df[c])
                              else "text")} for c in df.columns],
        "chart_suggestions": suggest_charts(df),
    }
    if prof:
        payload["profile"] = prof
    return payload


def _chart(spec, df=None, theme_name: str | None = None) -> str | None:
    if not spec:
        return None
    try:
        return render_chart(spec, df, STATIC_DIR / "generated", theme=_theme(theme_name))
    except Exception:
        traceback.print_exc()
        return None


def _load_settings() -> dict:
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_settings(data: dict) -> dict:
    current = _load_settings()
    current.update(data)
    SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_FILE.write_text(json.dumps(current, ensure_ascii=False, indent=2), encoding="utf-8")
    return current


def _unique_name(base: str, used: set[str]) -> str:
    name = re.sub(r"\s+", "_", (base or "table").strip()) or "table"
    candidate = name
    n = 2
    while candidate in used:
        candidate = f"{name}_{n}"
        n += 1
    used.add(candidate)
    return candidate


def _save_table_dataframe(df: pd.DataFrame, name: str, meta: dict) -> dict:
    saved = save_dataset(df, name, {"source": "folder", **meta})
    return {
        "id": saved["id"], "name": name, "rows": int(len(df)),
        "columns": [str(c) for c in df.columns],
        "file": meta.get("file", ""), "relpath": meta.get("relpath", ""),
    }


def _join_model_payload(tables: dict[str, pd.DataFrame], relationships: list[dict],
                        base: str | None, name: str,
                        table_ids: dict[str, str] | None = None):
    if not relationships:
        raise ApiError("没有识别到可连接的表间关系，请手动添加关系")
    joined, logs = join_tables(tables, relationships, base=base)
    model_dir = WORKSPACE / "models"
    model_dir.mkdir(exist_ok=True)
    sqlite_path = model_dir / f"model_{uuid.uuid4().hex[:8]}.sqlite"
    db = build_sqlite(tables, sqlite_path)
    saved = save_dataset(joined, name or "多表连接结果",
                         {"source": "model", "sqlite": str(sqlite_path)})
    payload = _payload(saved["id"])
    table_ids = table_ids or {}
    model = {
        "tables": [{"id": table_ids.get(k, ""), "name": k, "rows": len(v),
                    "columns": [str(c) for c in v.columns]}
                   for k, v in tables.items()],
        "relationships": relationships,
        "join_logs": logs,
        "sqlite": str(sqlite_path),
        "schema": db.get("tables"),
        "joined_dataset_id": saved["id"],
        "schema_live": schema(sqlite_path),
    }
    return payload, model


def _folder_payload(tables: list[dict], docs: list[dict], dfs: dict[str, pd.DataFrame],
                    errors: list[str], root: str = "") -> dict:
    relationships, base = infer_relationships(dfs) if len(dfs) >= 2 else ([], next(iter(dfs), ""))
    return {
        "root": root,
        "tables": tables,
        "docs": docs,
        "errors": errors[:20],
        "relationships": relationships,
        "base": base,
    }


def _import_uploaded_folder(files, paths: list[str]) -> dict:
    used: set[str] = set()
    tables, docs, dfs, errors = [], [], {}, []
    for idx, f in enumerate(files):
        if not f or not f.filename:
            continue
        rel = paths[idx] if idx < len(paths) else f.filename
        rel = rel.replace("\\", "/")
        ext = Path(f.filename).suffix.lower()
        raw = f.read()
        if not raw:
            continue
        if ext in TABLE_EXTS and len(tables) < 60:
            path = save_upload(raw, f.filename, UPLOAD_DIR / "folders")
            try:
                df, _ = read_table(path)
                if df.empty:
                    errors.append(f"{rel}：没有数据")
                    continue
                name = _unique_name(Path(f.filename).stem, used)
                tables.append(_save_table_dataframe(df, name, {
                    "file": path.name, "relpath": rel, "size": len(raw),
                }))
                dfs[name] = df
            except Exception as exc:
                errors.append(f"{rel} 读取失败：{exc}")
        elif ext in DOC_EXTS and len(docs) < 30:
            try:
                docs.append(save_document(raw, f.filename, relpath=rel))
            except Exception as exc:
                errors.append(f"{rel} 解析失败：{exc}")
    return _folder_payload(tables, docs, dfs, errors)


def _scan_folder(root: Path) -> dict:
    used: set[str] = set()
    tables, docs, dfs, errors = [], [], {}, []
    total = 0
    count = 0
    for p in sorted(root.rglob("*")):
        if count >= MAX_FOLDER_FILES:
            errors.append(f"文件数超过 {MAX_FOLDER_FILES}，已截断")
            break
        if not p.is_file():
            continue
        if any(part.startswith(".") or part == "__pycache__" for part in p.parts):
            continue
        if p.name.startswith("~$"):
            continue
        ext = p.suffix.lower()
        if ext not in TABLE_EXTS and ext not in DOC_EXTS:
            continue
        try:
            size = p.stat().st_size
        except OSError:
            continue
        if size <= 0 or total + size > MAX_FOLDER_BYTES:
            continue
        total += size
        count += 1
        rel = str(p.relative_to(root)).replace("\\", "/")
        if ext in TABLE_EXTS and len(tables) < 60:
            try:
                df, _ = read_table(p)
                if df.empty:
                    continue
                name = _unique_name(p.stem, used)
                tables.append(_save_table_dataframe(df, name, {
                    "file": p.name, "relpath": rel, "size": size,
                }))
                dfs[name] = df
            except Exception as exc:
                errors.append(f"{rel} 读取失败：{exc}")
        elif ext in DOC_EXTS and len(docs) < 30:
            try:
                docs.append(save_document_file(p, relpath=rel))
            except Exception as exc:
                errors.append(f"{rel} 解析失败：{exc}")
    return _folder_payload(tables, docs, dfs, errors, root=str(root))


@app.get("/")
def index():
    themes = []
    for p in sorted(THEME_DIR.glob("*.json")):
        try:
            t = json.loads(p.read_text(encoding="utf-8"))
            themes.append({"file": p.stem, "name": t.get("name", p.stem), "accent": t.get("accent", "#2563eb")})
        except Exception:
            continue
    return render_template("index.html", samples=SAMPLES, themes=themes,
                           default_theme="ocean")


@app.get("/api/health")
def health():
    return ok(status="ready", time=datetime.now().isoformat(timespec="seconds"),
              pandas=pd.__version__, python=sys.version.split()[0])


def _excel_installed() -> bool:
    try:
        import winreg

        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CurVer"))
        return True
    except Exception:
        return False


def _excel_executable() -> str | None:
    """Resolve Microsoft Excel explicitly; .xlsm may default to WPS on this machine."""
    import winreg

    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for sub in (
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe",
        ):
            try:
                with winreg.OpenKey(hive, sub) as key:
                    value, _ = winreg.QueryValueEx(key, None)
                    path = Path(str(value).strip('"'))
                    if path.is_file():
                        return str(path)
            except Exception:
                continue
    for path in (
        Path(r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE"),
        Path(r"C:\Program Files\Microsoft Office\Office16\EXCEL.EXE"),
    ):
        if path.is_file():
            return str(path)
    return None


def _open_template_with_excel() -> str:
    excel = _excel_executable()
    if excel:
        subprocess.Popen([excel, str(TEMPLATE_FILE)], close_fds=True)
        return excel
    os.startfile(str(TEMPLATE_FILE))
    return "system-default"


@app.get("/api/desktop/info")
def desktop_info():
    return ok(
        desktop=DESKTOP,
        template_exists=TEMPLATE_FILE.exists(),
        template=str(TEMPLATE_FILE),
        workspace=str(WORKSPACE),
        excel_installed=_excel_installed() if DESKTOP else False,
    )


@app.post("/api/desktop/open-template")
def desktop_open_template():
    if not DESKTOP:
        raise ApiError("仅桌面版支持直接打开 Excel 模板", 403)
    if not TEMPLATE_FILE.exists():
        raise ApiError("Excel 模板不存在，请重新安装或构建模板", 404)
    try:
        opener = _open_template_with_excel()
    except OSError as exc:
        raise ApiError(f"无法调用 Excel 打开模板：{exc}", 500)
    return ok(path=str(TEMPLATE_FILE), opener=opener)


@app.post("/api/desktop/open-workspace")
def desktop_open_workspace():
    if not DESKTOP:
        raise ApiError("仅桌面版支持打开工作目录", 403)
    try:
        os.startfile(str(WORKSPACE))
    except OSError as exc:
        raise ApiError(f"无法打开工作目录：{exc}", 500)
    return ok(path=str(WORKSPACE))


@app.get("/api/samples")
def samples():
    out = []
    for s in SAMPLES:
        p = SAMPLE_DIR / s["file"]
        if p.exists():
            out.append({**s, "size": p.stat().st_size, "rows_hint": "—"})
    return ok(samples=out)


@app.post("/api/sample")
def load_sample():
    data = request.get_json(silent=True) or {}
    name = str(data.get("file") or "")
    match = next((s for s in SAMPLES if s["file"] == name), None)
    if not match:
        raise ApiError("未知样例文件")
    p = SAMPLE_DIR / name
    if not p.exists():
        raise ApiError("样例文件缺失", 404)
    df, meta = read_table(p)
    meta["name"] = match["label"]
    meta["meta"] = {"source": "sample", "size": p.stat().st_size, "industry": match["industry"]}
    saved = save_dataset(df, match["label"], {"source": "sample", "file": name,
                                              "size": p.stat().st_size,
                                              "industry": match["industry"]})
    return ok(**{**_payload(saved["id"]), "source_file": name, "sheets": meta.get("sheets", [])})


@app.post("/api/sample/pack")
def load_sample_pack():
    data = request.get_json(silent=True) or {}
    pack = str(data.get("pack") or "")
    match = next((s for s in SAMPLES if s.get("pack") == pack), None)
    if not match:
        raise ApiError("未知多表样例包")
    files = match.get("files") or [match["file"]]
    dfs: dict[str, pd.DataFrame] = {}
    table_ids: dict[str, str] = {}
    for name in files:
        p = SAMPLE_DIR / name
        if not p.exists():
            raise ApiError(f"样例文件缺失：{name}", 404)
        df, _ = read_table(p)
        key = p.stem
        dfs[key] = df
        saved = save_dataset(df, f"{match['label']} · {key}", {
            "source": "sample_pack", "file": name, "industry": match["industry"],
            "pack": pack, "size": p.stat().st_size,
        })
        table_ids[key] = saved["id"]
    if len(dfs) < 2:
        raise ApiError("多表样例包至少需要两张表")
    relationships, base = infer_relationships(dfs)
    if not relationships:
        raise ApiError("样例包未识别到表间关系")
    payload, model = _join_model_payload(
        dfs, relationships, base, match["label"], table_ids=table_ids)
    return ok(**payload, model=model, pack=pack, source_files=files)


@app.post("/api/upload")
def upload():
    f = request.files.get("file")
    if not f or not f.filename:
        raise ApiError("请选择文件")
    ext = Path(f.filename).suffix.lower()
    if ext not in (".csv", ".txt", ".xlsx", ".xlsm", ".xls"):
        raise ApiError("支持 CSV / XLSX / XLSM / XLS 文件")
    raw = f.read()
    if not raw:
        raise ApiError("文件为空")
    saved_path = save_upload(raw, f.filename, UPLOAD_DIR)
    sheet = request.form.get("sheet") or None
    try:
        df, meta = read_table(saved_path, sheet=sheet)
    except Exception as exc:
        raise ApiError(f"读取失败：{exc}")
    if df.empty:
        raise ApiError("文件中没有可用数据")
    name = Path(f.filename).stem
    saved = save_dataset(df, name, {"source": "upload", "file": saved_path.name,
                                    "size": len(raw), "sheets": meta.get("sheets", []),
                                    "sheet": meta.get("sheet")})
    return ok(**{**_payload(saved["id"]),
                 "sheets": meta.get("sheets", []), "active_sheet": meta.get("sheet"),
                 "file_token": saved_path.name})


@app.get("/api/settings")
def get_settings():
    return ok(settings=_load_settings(), ai=ai_status())


@app.post("/api/settings")
def set_settings():
    data = request.get_json(silent=True) or {}
    path = str(data.get("work_path") or "").strip()
    if path and not Path(path).expanduser().is_dir():
        raise ApiError("工作路径不存在或不是文件夹")
    saved = _save_settings({"work_path": str(Path(path).expanduser()) if path else ""})
    return ok(settings=saved)


@app.post("/api/settings/browse")
def browse_settings():
    code = (
        "import tkinter as tk\n"
        "from tkinter import filedialog\n"
        "r=tk.Tk(); r.withdraw(); r.attributes('-topmost', True)\n"
        "p=filedialog.askdirectory(title='选择工作路径')\n"
        "r.destroy(); print(p or '')\n"
    )
    try:
        proc = subprocess.run([sys.executable, "-c", code], capture_output=True,
                              text=True, timeout=180)
    except Exception as exc:
        raise ApiError(f"无法打开目录选择器：{exc}")
    lines = [ln.strip() for ln in (proc.stdout or "").splitlines() if ln.strip()]
    if proc.returncode != 0 or not lines:
        raise ApiError((proc.stderr or "未选择目录").strip()[-300:])
    path = Path(lines[-1]).expanduser()
    if not path.is_dir():
        raise ApiError("选择的路径无效")
    _save_settings({"work_path": str(path)})
    return ok(path=str(path), settings=_load_settings())


@app.post("/api/folder/import")
def folder_import():
    files = request.files.getlist("files")
    if not files:
        raise ApiError("没有收到文件")
    try:
        paths = json.loads(request.form.get("paths") or "[]")
    except Exception:
        paths = []
    result = _import_uploaded_folder(files, paths)
    return ok(**result)


@app.post("/api/folder/scan")
def folder_scan():
    data = request.get_json(silent=True) or {}
    raw = str(data.get("path") or _load_settings().get("work_path") or "").strip()
    if not raw:
        raise ApiError("请先设置工作路径")
    root = Path(raw).expanduser()
    if not root.is_dir():
        raise ApiError("工作路径不存在或不是文件夹")
    return ok(**_scan_folder(root))


@app.post("/api/doc/upload")
def doc_upload():
    files = request.files.getlist("files") or ([request.files["file"]] if "file" in request.files else [])
    if not files:
        raise ApiError("请选择 PDF / Word / PPT / Markdown 文件")
    docs, errors = [], []
    for f in files:
        if not f or not f.filename:
            continue
        ext = Path(f.filename).suffix.lower()
        if ext not in DOC_EXTS:
            errors.append(f"{f.filename}：不支持的文档格式")
            continue
        try:
            docs.append(save_document(f.read(), f.filename,
                                      relpath=request.form.get("relpath", "")))
        except Exception as exc:
            errors.append(f"{f.filename}：{exc}")
    if not docs:
        raise ApiError("；".join(errors) or "没有可解析的文档")
    return ok(docs=docs, errors=errors, ai=ai_status())


@app.get("/api/docs")
def docs_list():
    return ok(docs=list_documents(), ai=ai_status())


@app.get("/api/doc/<doc_id>")
def doc_detail(doc_id):
    doc = load_document(doc_id)
    if not doc:
        raise ApiError("文档不存在")
    return ok(doc=doc)


@app.delete("/api/doc/<doc_id>")
def doc_delete(doc_id):
    return ok(deleted=delete_document(doc_id))


@app.post("/api/doc/ask")
def doc_ask():
    data = request.get_json(silent=True) or {}
    doc = load_document(data.get("doc_id") or "")
    if not doc:
        raise ApiError("请先选择已导入的文档")
    question = str(data.get("question") or "").strip()
    if not question:
        raise ApiError("请输入问题")
    return ok(answer=ask_document(doc, question), ai=ai_status())


@app.get("/api/ai/status")
def ai_state():
    return ok(ai=ai_status())


@app.get("/api/dataset/<dataset_id>")
def dataset_detail(dataset_id):
    return ok(**_payload(dataset_id))


@app.get("/api/dataset/<dataset_id>/csv")
def dataset_csv(dataset_id):
    df, meta = _df(dataset_id)
    return send_file(io.BytesIO(dataframe_to_csv_bytes(df)), mimetype="text/csv",
                     as_attachment=True, download_name=f"{meta.get('name', 'data')}.csv")


@app.post("/api/profile")
def profile_only():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    return ok(profile=profile_df(df))


@app.post("/api/clean/auto")
def clean_auto():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    return ok(config=auto_config(df), profile=profile_df(df))


@app.post("/api/clean")
def clean():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    config = data.get("config") or {}
    df, meta = _df(dataset_id)
    try:
        cleaned, log, stats = apply_cleaning(df, config)
    except Exception as exc:
        raise ApiError(f"清洗失败：{exc}")
    if cleaned.empty:
        raise ApiError("清洗后没有数据，请放宽过滤/缺失值规则")
    name = f"{meta.get('name', '数据')}（已清洗）"
    saved = save_dataset(cleaned, name, {"source": "cleaned", "parent": dataset_id,
                                         "config": config, "log": log, "stats": stats})
    prof = profile_df(cleaned)
    return ok(**{**_payload(saved["id"], with_profile=False),
                 "profile": prof, "cleaning": {"log": log, "stats": stats, "config": config},
                 "parent_id": dataset_id})


@app.post("/api/pivot")
def pivot():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    try:
        res = build_pivot(
            df,
            rows=data.get("rows") or [],
            cols=data.get("cols") or [],
            values=data.get("values") or [],
            aggfunc=data.get("aggfunc", "sum"),
            fill_value=data.get("fill_value", 0),
            margins=bool(data.get("margins", True)),
            margins_name=data.get("margins_name", "总计"),
            date_grain=data.get("date_grain"),
            date_column=data.get("date_column"),
            sort_by_total=bool(data.get("sort_by_total", False)),
        )
    except Exception as exc:
        raise ApiError(str(exc))
    chart_spec = res.pop("chart", None)
    res.pop("pivot_frame", None)
    url = _chart(chart_spec, df, data.get("theme"))
    return ok(pivot=res, chart_url=url)


@app.get("/api/stats/methods")
def stats_methods():
    return ok(methods=methods_catalog())


@app.post("/api/stats")
def stats_run():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    method = data.get("method")
    params = data.get("params") or {}
    try:
        res = run_stats(df, method, params)
    except Exception as exc:
        raise ApiError(str(exc))
    chart_spec = res.pop("chart", None)
    url = _chart(chart_spec, df, data.get("theme"))
    return ok(result=res, chart_url=url)


@app.get("/api/optimize/models")
def optimize_models():
    return ok(models=optimize_catalog())


@app.post("/api/optimize")
def optimize_run():
    data = request.get_json(silent=True) or {}
    model = data.get("model")
    params = data.get("params") or {}
    try:
        res = run_optimize(model, params)
    except Exception as exc:
        raise ApiError(str(exc))
    chart_spec = res.pop("chart", None)
    url = _chart(chart_spec, None, data.get("theme"))
    return ok(result=res, chart_url=url)


@app.post("/api/chart")
def chart_custom():
    data = request.get_json(silent=True) or {}
    df = None
    if data.get("dataset_id"):
        df, _ = _df(data["dataset_id"])
    spec = data.get("spec") or {}
    try:
        url = render_chart(spec, df, STATIC_DIR / "generated", theme=_theme(data.get("theme")),
                           filename=data.get("filename"))
    except Exception as exc:
        raise ApiError(f"绘图失败：{exc}")
    return ok(chart_url=url, spec=spec)


@app.post("/api/chart/build")
def chart_build():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    kind = (data.get("kind") or "bar").lower()
    x = data.get("x")
    ys = [y for y in (data.get("y") or []) if y in df.columns]
    group = data.get("group") if data.get("group") in df.columns else None
    agg = data.get("agg") or "sum"
    title = data.get("title") or ""
    if x and x not in df.columns:
        raise ApiError("X 字段不存在")
    spec = {"type": kind, "title": title}
    agg_table = None
    try:
        if kind in ("bar", "column", "line", "area", "pie", "donut", "pareto"):
            if not x or not ys:
                raise ApiError("请选择 X 字段与至少一个 Y 字段")
            work = df[[x] + ys].copy()
            work[x] = work[x].astype(str)
            if agg == "count":
                g = work.groupby(x, observed=True)[ys[0]].count().reset_index(name=ys[0])
            elif agg == "mean":
                g = work.groupby(x, observed=True)[ys].mean().reset_index()
            else:
                g = work.groupby(x, observed=True)[ys].sum().reset_index()
            g = g.sort_values(ys[0], ascending=False).head(int(data.get("top") or 30))
            labels = g[x].astype(str).tolist()
            spec.update({"labels": labels,
                         "series": [{"name": y, "values": g[y].round(4).tolist()} for y in ys]})
            agg_table = table(g, name="图表聚合数据")
            if kind in ("pie", "donut"):
                spec = {"type": kind, "title": title, "labels": labels,
                        "values": g[ys[0]].round(4).tolist()}
            if kind == "pareto":
                spec = {"type": "pareto", "title": title, "labels": labels,
                        "values": g[ys[0]].round(4).tolist()}
        elif kind in ("histogram", "hist"):
            if not x:
                raise ApiError("请选择数值字段")
            spec.update({"x": x, "values": [v for v in pd.to_numeric(df[x], errors="coerce").dropna().head(5000).tolist()]})
        elif kind == "scatter":
            if not x or not ys:
                raise ApiError("请选择 X/Y 字段")
            sample = df[[x, ys[0]] + ([group] if group else [])].dropna().head(800)
            spec.update({"points": [[float(a), float(b)] for a, b in zip(sample[x], sample[ys[0]])],
                         "x_label": x, "y_label": ys[0], "groups": sample[group].astype(str).tolist() if group else []})
        elif kind == "box":
            if not ys:
                raise ApiError("请选择数值字段")
            spec.update({"x": x, "y": ys[0]})
        elif kind == "heatmap":
            nums = df.select_dtypes("number").columns.tolist()[:12]
            if len(nums) < 2:
                raise ApiError("至少需要两个数值字段")
            corr = df[nums].corr().round(3)
            spec.update({"matrix": corr.values.tolist(), "x_labels": [str(c) for c in nums],
                         "y_labels": [str(c) for c in nums]})
            agg_table = table(corr.reset_index().rename(columns={"index": "字段"}), name="相关系数矩阵")
        else:
            raise ApiError(f"不支持的图表类型：{kind}")
    except ApiError:
        raise
    except Exception as exc:
        raise ApiError(f"图表数据准备失败：{exc}")
    url = _chart(spec, df, data.get("theme"))
    return ok(chart_url=url, spec=spec, table=agg_table)


@app.get("/api/themes")
def themes():
    out = []
    for p in sorted(THEME_DIR.glob("*.json")):
        try:
            t = json.loads(p.read_text(encoding="utf-8"))
            out.append(t)
        except Exception:
            continue
    return ok(themes=out)


@app.post("/api/export")
def export():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    df, meta = _df(dataset_id)
    prof = data.get("profile") or profile_df(df)
    cleaning = data.get("cleaning") or {}
    preview = df
    if cleaning.get("config"):
        try:
            preview, logs, stats = apply_cleaning(df, cleaning["config"])
            cleaning = {"config": cleaning["config"], "log": logs, "stats": stats}
        except Exception:
            preview = df
    out_dir = OUTPUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    filename = f"report_{datetime.now():%Y%m%d_%H%M%S}_{uuid.uuid4().hex[:4]}.xlsx"
    path = out_dir / filename
    try:
        export_report(
            path, title=data.get("title") or "数据分析报告",
            dataset_name=meta.get("name", "数据集"),
            profile=prof, cleaning=cleaning, preview=preview,
            pivot=data.get("pivot"), stats_results=data.get("stats_results") or [],
            optimize=data.get("optimize") or [], charts=data.get("charts") or [],
            model=data.get("model"), sql=data.get("sql"),
            notes=data.get("notes") or [], theme=_theme(data.get("theme")),
        )
    except Exception as exc:
        traceback.print_exc()
        raise ApiError(f"导出失败：{exc}")
    return ok(filename=filename, download_url=f"/api/download/{filename}",
              size=path.stat().st_size)


@app.get("/api/download/<path:filename>")
def download(filename):
    safe = Path(filename).name
    path = OUTPUT_DIR / safe
    if not path.exists():
        raise ApiError("文件不存在", 404)
    return send_from_directory(OUTPUT_DIR, safe, as_attachment=True, download_name=safe)


@app.post("/api/model/upload")
def model_upload():
    files = request.files.getlist("files")
    if not files:
        raise ApiError("请选择文件")
    tables = []
    for f in files:
        if not f.filename:
            continue
        raw = f.read()
        path = save_upload(raw, f.filename, UPLOAD_DIR / "model")
        try:
            df, meta = read_table(path)
        except Exception as exc:
            raise ApiError(f"{f.filename} 读取失败：{exc}")
        saved = save_dataset(df, Path(f.filename).stem,
                             {"source": "model", "file": path.name, "size": len(raw)})
        tables.append({"id": saved["id"], "name": Path(f.filename).stem,
                       "rows": len(df), "columns": [str(c) for c in df.columns]})
    if not tables:
        raise ApiError("没有可用数据表")
    return ok(tables=tables)


@app.post("/api/model/join")
def model_join():
    data = request.get_json(silent=True) or {}
    tables_in = data.get("tables") or []
    relationships = data.get("relationships") or []
    if not tables_in:
        raise ApiError("请先加入数据表")
    tables = {}
    table_ids = {}
    for t in tables_in:
        df, _ = _df(t.get("id"))
        name = str(t.get("name") or "")
        if not name:
            raise ApiError("表名不能为空")
        tables[name] = df
        table_ids[name] = str(t.get("id") or "")
    try:
        if relationships:
            payload, model = _join_model_payload(
                tables, relationships, data.get("base"), data.get("name") or "多表连接结果",
                table_ids=table_ids)
            return ok(**payload, model=model)
        base = data.get("base") or next(iter(tables))
        joined, logs = tables[base].copy(), []
    except Exception as exc:
        raise ApiError(str(exc))
    model_dir = WORKSPACE / "models"
    model_dir.mkdir(exist_ok=True)
    sqlite_path = model_dir / f"model_{uuid.uuid4().hex[:8]}.sqlite"
    db = build_sqlite(tables, sqlite_path)
    saved = save_dataset(joined, data.get("name") or "多表连接结果",
                         {"source": "model", "sqlite": str(sqlite_path)})
    payload = _payload(saved["id"])
    return ok(**payload, model={
        "tables": [{"name": k, "rows": len(v), "columns": [str(c) for c in v.columns]} for k, v in tables.items()],
        "relationships": relationships, "join_logs": logs, "sqlite": str(sqlite_path),
        "schema": db.get("tables"), "joined_dataset_id": saved["id"], "schema_live": schema(sqlite_path),
    })


@app.post("/api/model/auto")
def model_auto():
    data = request.get_json(silent=True) or {}
    tables_in = data.get("tables") or []
    if len(tables_in) < 2:
        raise ApiError("至少需要两张表才能自动建模")
    tables = {}
    table_ids = {}
    for t in tables_in:
        df, _ = _df(t.get("id"))
        name = str(t.get("name") or "")
        if not name:
            raise ApiError("表名不能为空")
        tables[name] = df
        table_ids[name] = str(t.get("id") or "")
    relationships, base = infer_relationships(tables)
    if not relationships:
        return ok(relationships=[], base=base,
                  message="没有识别到可靠的同名列关系，请手动添加关系")
    try:
        payload, model = _join_model_payload(
            tables, relationships, data.get("base") or base,
            data.get("name") or "自动建模结果", table_ids=table_ids)
    except Exception as exc:
        raise ApiError(str(exc))
    return ok(**payload, model=model, inferred=True)


@app.post("/api/model/sql")
def model_sql():
    data = request.get_json(silent=True) or {}
    path = Path(data.get("path") or "")
    if not path.is_absolute():
        path = WORKSPACE / path
    path = path.resolve()
    if not str(path).startswith(str(WORKSPACE.resolve())) or not path.exists():
        raise ApiError("数据库路径无效")
    try:
        res = run_sql(path, data.get("sql") or "", int(data.get("limit") or 1000))
    except Exception as exc:
        raise ApiError(str(exc))
    return ok(result=res, query=data.get("sql"))


@app.get("/api/model/schema")
def model_schema():
    path = Path(request.args.get("path") or "")
    if not path.is_absolute():
        path = WORKSPACE / path
    path = path.resolve()
    if not str(path).startswith(str(WORKSPACE.resolve())) or not path.exists():
        raise ApiError("数据库路径无效")
    return ok(schema=schema(path))


@app.post("/api/state")
def state_save():
    data = request.get_json(silent=True) or {}
    sid = save_state(data.get("state") or {}, data.get("id"))
    return ok(state_id=sid)


@app.get("/api/state/<state_id>")
def state_load(state_id):
    try:
        return ok(**_state_payload(state_id))
    except FileNotFoundError:
        raise ApiError("状态不存在", 404)


def _state_payload(state_id: str):
    s = load_state(state_id)
    return {"state_id": state_id, "state": s.get("state"), "updated_at": s.get("updated_at")}


@app.get("/api/datasets")
def datasets():
    return ok(datasets=list_datasets())


@app.delete("/api/dataset/<dataset_id>")
def dataset_delete(dataset_id):
    return ok(deleted=delete_dataset(dataset_id))


# ---------------------------------------------------------------- P0 数据底座
@app.get("/api/p0/catalog")
def p0_catalog():
    return ok(
        connections=connection_types(),
        mapping_templates=mapping_templates(),
        field_types=field_types(),
        quality=quality_catalog(),
        mapping_profiles=list_mapping_profiles(),
        quality_profiles=list_quality_profiles(),
    )


@app.get("/api/connections")
def connections_list():
    return ok(connections=list_connections())


@app.post("/api/connections")
def connections_save():
    data = request.get_json(silent=True) or {}
    try:
        item = save_connection(data)
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(connection=item)


@app.delete("/api/connection/<connection_id>")
def connection_delete(connection_id):
    used = [j.get("name") for j in list_jobs() if j.get("connection_id") == connection_id]
    if used:
        raise ApiError(f"连接仍被任务使用：{', '.join(str(x) for x in used)}")
    return ok(deleted=delete_connection(connection_id))


def _connection_from_payload(data: dict) -> dict:
    if data.get("id"):
        try:
            return get_connection(data["id"])
        except ValueError as exc:
            raise ApiError(str(exc))
    item = data.get("connection") or data
    if not item.get("type"):
        raise ApiError("请选择连接类型")
    return item


@app.post("/api/connection/test")
def connection_test():
    data = request.get_json(silent=True) or {}
    item = _connection_from_payload(data)
    return ok(**test_connection(item))


@app.post("/api/connection/run")
def connection_run():
    data = request.get_json(silent=True) or {}
    try:
        item = get_connection(data.get("id"))
        df = run_connection(item)
    except ValueError as exc:
        raise ApiError(str(exc))
    saved = save_dataset(df, data.get("name") or item.get("name") or "连接数据", {
        "source": "connector",
        "connection_id": item.get("id"),
        "connection_name": item.get("name"),
        "connection_type": item.get("type"),
    })
    payload = _payload(saved["id"])
    payload["connection"] = item
    return ok(**payload)


def _mapping_rules(data: dict, df) -> list[dict]:
    if data.get("template_id"):
        match = match_template(df, data["template_id"])
        return match["rules"]
    if data.get("profile_id"):
        return get_mapping_profile(data["profile_id"]).get("rules") or []
    rules = data.get("rules")
    if not isinstance(rules, list):
        raise ApiError("缺少字段映射规则")
    return rules


@app.get("/api/mappings")
def mappings_list():
    return ok(mappings=list_mapping_profiles())


@app.post("/api/mappings")
def mappings_save():
    data = request.get_json(silent=True) or {}
    try:
        item = save_mapping_profile(data)
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(mapping=item)


@app.delete("/api/mapping/<profile_id>")
def mapping_delete(profile_id):
    return ok(deleted=delete_mapping_profile(profile_id))


@app.post("/api/mapping/infer")
def mapping_infer():
    data = request.get_json(silent=True) or {}
    try:
        df, _ = _df(data.get("dataset_id"))
    except FileNotFoundError:
        raise ApiError("请先导入数据集", 404)
    return ok(**infer_mapping(df))


@app.post("/api/mapping/match")
def mapping_match():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    try:
        return ok(**match_template(df, data.get("template_id")))
    except ValueError as exc:
        raise ApiError(str(exc))


@app.post("/api/mapping/preview")
def mapping_preview():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    rules = _mapping_rules(data, df)
    try:
        out, log = apply_mapping(df, rules, keep_unmapped=bool(data.get("keep_unmapped", True)))
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(preview=table(out.head(30), name="映射预览"), log=log,
              columns=[str(c) for c in out.columns], rows=int(len(out)))


@app.post("/api/mapping/apply")
def mapping_apply():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    rules = _mapping_rules(data, df)
    try:
        out, log = apply_mapping(df, rules, keep_unmapped=bool(data.get("keep_unmapped", True)))
    except ValueError as exc:
        raise ApiError(str(exc))
    saved = save_dataset(out, data.get("name") or "映射结果", {
        "source": "mapping",
        "parent_id": data.get("dataset_id"),
        "mapping_id": data.get("profile_id", ""),
        "mapping_template": data.get("template_id", ""),
        "mapping_log": log,
    })
    payload = _payload(saved["id"])
    payload["mapping"] = log
    return ok(**payload)


@app.get("/api/qualities")
def qualities_list():
    return ok(qualities=list_quality_profiles())


@app.post("/api/qualities")
def qualities_save():
    data = request.get_json(silent=True) or {}
    try:
        item = save_quality_profile(data)
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(quality=item)


@app.delete("/api/quality/<profile_id>")
def quality_delete(profile_id):
    return ok(deleted=delete_quality_profile(profile_id))


@app.post("/api/quality/suggest")
def quality_suggest():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    return ok(rules=suggest_rules(df))


@app.post("/api/quality/run")
def quality_run():
    data = request.get_json(silent=True) or {}
    df, _ = _df(data.get("dataset_id"))
    if data.get("profile_id"):
        rules = get_quality_profile(data["profile_id"]).get("rules") or []
    else:
        rules = data.get("rules")
    if not isinstance(rules, list):
        raise ApiError("缺少质量规则")
    return ok(result=run_quality(df, rules))


@app.get("/api/jobs")
def jobs_list():
    return ok(jobs=list_jobs())


@app.post("/api/jobs")
def jobs_save():
    data = request.get_json(silent=True) or {}
    try:
        item = save_job(data)
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(job=item)


@app.delete("/api/job/<job_id>")
def job_delete(job_id):
    return ok(deleted=delete_job(job_id))


@app.post("/api/job/<job_id>/toggle")
def job_toggle(job_id):
    data = request.get_json(silent=True) or {}
    try:
        item = toggle_job(job_id, data.get("enabled"))
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(job=item)


@app.post("/api/job/<job_id>/run")
def job_run(job_id):
    try:
        run = execute_job(job_id)
    except ValueError as exc:
        raise ApiError(str(exc))
    payload = {"run": run}
    if run.get("dataset_id"):
        payload.update(_payload(run["dataset_id"]))
    return ok(**payload)


@app.get("/api/job/runs")
def job_runs():
    return ok(runs=list_runs(request.args.get("job_id"), int(request.args.get("limit") or 50)))


@app.get("/api/report/templates")
def report_templates_list():
    return ok(**report_catalog())


@app.post("/api/report/build")
def report_build():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    if not dataset_id:
        return jsonify(ok=False, error="缺少 dataset_id"), 400
    try:
        result = build_template_report(
            dataset_id,
            data.get("template_id") or "sales",
            title=data.get("title"),
            theme=DEFAULT_THEME,
        )
        return ok(**result)
    except ValueError as exc:
        return jsonify(ok=False, error=str(exc)), 400
    except Exception as exc:
        traceback.print_exc()
        return jsonify(ok=False, error=f"生成报表失败：{exc}"), 500


# ---------------------------------------------------------------- P1 语义层 / 场景 / 治理
@app.get("/api/p1/catalog")
def p1_catalog():
    return ok(
        metrics=metrics_catalog(),
        formulas=formula_templates,
        scenarios=list_snapshots(),
        security=get_security(),
    )


@app.get("/api/metrics")
def metrics_list():
    return ok(metrics=list_metrics(request.args.get("industry")))


@app.post("/api/metrics/evaluate")
def metrics_evaluate():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    if not dataset_id:
        raise ApiError("缺少 dataset_id")
    try:
        df, meta = load_dataset(dataset_id)
    except FileNotFoundError:
        raise ApiError("数据集不存在", 404)
    return ok(dataset={"id": dataset_id, "name": meta.get("name"), "rows": len(df)},
              metrics=evaluate_metrics(df, data.get("metric_ids")))


@app.post("/api/metrics")
def metrics_save():
    try:
        item = save_metric(request.get_json(silent=True) or {})
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(metric=item)


@app.delete("/api/metric/<metric_id>")
def metrics_delete(metric_id):
    try:
        return ok(deleted=delete_metric(metric_id))
    except ValueError as exc:
        raise ApiError(str(exc))


@app.get("/api/scenarios")
def scenarios_list():
    return ok(scenarios=list_snapshots(request.args.get("dataset_id")))


@app.post("/api/scenarios")
def scenarios_save():
    data = request.get_json(silent=True) or {}
    try:
        item = save_snapshot(
            data.get("dataset_id"), data.get("label") or "场景",
            note=data.get("note") or "", locked=bool(data.get("locked")),
        )
    except FileNotFoundError:
        raise ApiError("数据集不存在", 404)
    except ValueError as exc:
        raise ApiError(str(exc))
    return ok(scenario=item)


@app.get("/api/scenario/<snapshot_id>")
def scenario_get(snapshot_id):
    try:
        return ok(scenario=get_snapshot(snapshot_id))
    except FileNotFoundError:
        raise ApiError("场景不存在", 404)


@app.get("/api/scenario/<snapshot_id>/preview")
def scenario_preview(snapshot_id):
    try:
        return ok(**preview_snapshot(snapshot_id))
    except FileNotFoundError:
        raise ApiError("场景不存在", 404)


@app.post("/api/scenario/<snapshot_id>/compare")
def scenario_compare(snapshot_id):
    data = request.get_json(silent=True) or {}
    try:
        return ok(**compare_snapshot(snapshot_id, data.get("dataset_id")))
    except FileNotFoundError:
        raise ApiError("场景或数据集不存在", 404)


@app.post("/api/scenario/<snapshot_id>/restore")
def scenario_restore(snapshot_id):
    data = request.get_json(silent=True) or {}
    try:
        ds = restore_snapshot(snapshot_id, data.get("name"))
    except FileNotFoundError:
        raise ApiError("场景不存在", 404)
    return ok(dataset=ds)


@app.post("/api/scenario/<snapshot_id>/lock")
def scenario_lock(snapshot_id):
    data = request.get_json(silent=True) or {}
    try:
        return ok(scenario=set_locked(snapshot_id, bool(data.get("locked", True))))
    except FileNotFoundError:
        raise ApiError("场景不存在", 404)


@app.delete("/api/scenario/<snapshot_id>")
def scenario_delete(snapshot_id):
    try:
        return ok(deleted=delete_snapshot(snapshot_id))
    except FileNotFoundError:
        raise ApiError("场景不存在", 404)
    except ValueError as exc:
        raise ApiError(str(exc))


@app.get("/api/security")
def security_get():
    return ok(**get_security(), audit=list_audit(80))


@app.post("/api/security")
def security_update():
    try:
        return ok(security=update_security(request.get_json(silent=True) or {}))
    except ValueError as exc:
        raise ApiError(str(exc))


@app.get("/api/security/audit")
def security_audit():
    return ok(entries=list_audit(int(request.args.get("limit") or 200)))


@app.post("/api/security/scan")
def security_scan():
    data = request.get_json(silent=True) or {}
    try:
        df, meta = load_dataset(data.get("dataset_id"))
    except FileNotFoundError:
        raise ApiError("数据集不存在", 404)
    return ok(dataset={"id": data.get("dataset_id"), "name": meta.get("name")},
              **scan_pii(df))


@app.post("/api/security/mask")
def security_mask():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    try:
        df, meta = load_dataset(dataset_id)
    except FileNotFoundError:
        raise ApiError("数据集不存在", 404)
    findings = scan_pii(df)
    columns = data.get("columns") or findings["columns"]
    if not columns:
        raise ApiError("未发现或未选择需要脱敏的字段")
    kinds = data.get("kinds") or None
    masked, applied = mask_dataframe(df, columns, kinds)
    saved = None
    if data.get("save", True):
        saved = save_dataset(masked, data.get("name") or f"{meta.get('name', '数据')}（脱敏）", {
            "source": "masked",
            "source_dataset_id": dataset_id,
            "masked_columns": applied,
        })
    return ok(
        applied=applied,
        findings=findings["findings"],
        dataset=saved,
        preview=table(masked.head(80), name="脱敏预览"),
    )


_scheduler_started = False


@app.before_request
def _ensure_scheduler():
    global _scheduler_started
    if not _scheduler_started:
        job_scheduler.start()
        _scheduler_started = True


@app.before_request
def _p1_write_guard():
    if request.method in {"POST", "PUT", "PATCH", "DELETE"} and request.path.startswith("/api/"):
        if request.path != "/api/security" and not can_write():
            return jsonify(ok=False, error="当前为只读角色，不能修改工作区"), 403
    return None


@app.after_request
def _p1_audit(response):
    if request.method in {"POST", "PUT", "PATCH", "DELETE"} and request.path.startswith("/api/"):
        if request.path not in {"/api/security/audit"}:
            try:
                log_event(f"{request.method} {request.path}", request.path, response.status_code)
            except Exception:
                pass
    return response


if __name__ == "__main__":
    print("\nExcel 数据工作台  ->  http://127.0.0.1:5000\n")
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True)
