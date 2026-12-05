"""P0 数据连接器：CSV / Excel / SQLite / HTTP API，ODBC 可选。

连接配置保存在 workspace/connections.json。所有读取都在本机完成；
API 连接只访问用户填写的 URL，不经过任何中转服务。
"""
from __future__ import annotations

import json
import sqlite3
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

from engine.io_utils import read_table
from engine.store import WORKSPACE

CONNECTIONS_FILE = WORKSPACE / "connections.json"
CONNECTOR_TYPES = [
    {
        "id": "csv", "label": "CSV / TSV 文件", "icon": "CSV",
        "fields": [
            {"key": "path", "label": "文件路径", "type": "file", "required": True},
            {"key": "header_row", "label": "表头行", "type": "number", "default": 1},
            {"key": "limit", "label": "最多读取行数（0=全部）", "type": "number", "default": 0},
        ],
    },
    {
        "id": "excel", "label": "Excel 工作簿", "icon": "XLSX",
        "fields": [
            {"key": "path", "label": "工作簿路径", "type": "file", "required": True},
            {"key": "sheet", "label": "工作表（空=第一张）", "type": "text", "default": ""},
            {"key": "header_row", "label": "表头行", "type": "number", "default": 1},
            {"key": "limit", "label": "最多读取行数（0=全部）", "type": "number", "default": 0},
        ],
    },
    {
        "id": "sqlite", "label": "SQLite 数据库", "icon": "DB",
        "fields": [
            {"key": "path", "label": "数据库文件", "type": "file", "required": True},
            {"key": "query", "label": "SELECT 查询", "type": "textarea", "required": True,
             "default": "SELECT * FROM my_table LIMIT 1000"},
        ],
    },
    {
        "id": "api", "label": "HTTP JSON API", "icon": "API",
        "fields": [
            {"key": "url", "label": "接口 URL", "type": "text", "required": True},
            {"key": "method", "label": "方法", "type": "select", "options": ["GET", "POST"], "default": "GET"},
            {"key": "headers", "label": "请求头 JSON（可含 Authorization）", "type": "textarea", "default": "{}"},
            {"key": "params", "label": "查询参数 JSON", "type": "textarea", "default": "{}"},
            {"key": "body", "label": "POST Body JSON", "type": "textarea", "default": ""},
            {"key": "records_path", "label": "记录数组路径（如 data.items）", "type": "text", "default": ""},
            {"key": "timeout", "label": "超时秒数", "type": "number", "default": 30},
        ],
    },
    {
        "id": "odbc", "label": "ODBC / 企业数据库（可选）", "icon": "ODBC",
        "fields": [
            {"key": "connection_string", "label": "ODBC 连接串", "type": "textarea", "required": True,
             "default": "DRIVER={SQL Server};SERVER=...;DATABASE=...;UID=...;PWD=..."},
            {"key": "query", "label": "SELECT 查询", "type": "textarea", "required": True,
             "default": "SELECT TOP 1000 * FROM my_table"},
        ],
    },
]

_lock = threading.RLock()


def connection_types() -> list[dict]:
    return CONNECTOR_TYPES


def _read() -> list[dict]:
    if not CONNECTIONS_FILE.exists():
        return []
    try:
        data = json.loads(CONNECTIONS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write(items: list[dict]) -> None:
    CONNECTIONS_FILE.parent.mkdir(parents=True, exist_ok=True)
    CONNECTIONS_FILE.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


def list_connections() -> list[dict]:
    with _lock:
        return _read()


def get_connection(connection_id: str) -> dict:
    for item in _read():
        if item.get("id") == connection_id:
            return item
    raise ValueError("连接不存在")


def _clean_config(ctype: str, config: dict) -> dict:
    allowed = {f["key"] for t in CONNECTOR_TYPES if t["id"] == ctype for f in t["fields"]}
    out = {}
    for key in allowed:
        if key in config and config[key] is not None:
            out[key] = config[key]
    if ctype in ("csv", "excel", "sqlite"):
        path = str(out.get("path", "")).strip()
        if not path:
            raise ValueError("请填写文件路径")
        out["path"] = path
    if ctype == "api":
        url = str(out.get("url", "")).strip()
        if not url.lower().startswith(("http://", "https://")):
            raise ValueError("API URL 必须以 http:// 或 https:// 开头")
        out["url"] = url
        out.setdefault("method", "GET")
        out.setdefault("headers", "{}")
        out.setdefault("params", "{}")
        out.setdefault("timeout", 30)
    if ctype in ("sqlite", "odbc") and not str(out.get("query", "")).strip():
        raise ValueError("请填写 SELECT 查询")
    return out


def save_connection(payload: dict) -> dict:
    name = str(payload.get("name", "")).strip()
    ctype = str(payload.get("type", "")).strip()
    if not name:
        raise ValueError("请填写连接名称")
    if ctype not in {t["id"] for t in CONNECTOR_TYPES}:
        raise ValueError("不支持的连接类型")
    with _lock:
        items = _read()
        existing = next((x for x in items if x.get("id") == payload.get("id")), None)
        item = existing or {
            "id": uuid.uuid4().hex[:12],
            "created_at": datetime.now().isoformat(timespec="seconds"),
        }
        item.update({
            "name": name,
            "type": ctype,
            "config": _clean_config(ctype, payload.get("config") or {}),
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        })
        if existing is None:
            items.append(item)
        else:
            items = [item if x.get("id") == item["id"] else x for x in items]
        _write(items)
        return item


def delete_connection(connection_id: str) -> bool:
    with _lock:
        items = _read()
        remain = [x for x in items if x.get("id") != connection_id]
        if len(remain) == len(items):
            return False
        _write(remain)
        return True


def _as_json(value: Any, field_name: str) -> Any:
    if value in (None, ""):
        return {}
    if isinstance(value, (dict, list)):
        return value
    try:
        return json.loads(str(value))
    except Exception as exc:
        raise ValueError(f"{field_name} 不是合法 JSON：{exc}") from exc


def _pick_path(data: Any, path: str) -> Any:
    """按点路径取嵌套 JSON，数字段表示列表下标。"""
    if not path:
        return data
    cur = data
    for part in path.split("."):
        if isinstance(cur, dict):
            if part not in cur:
                raise ValueError(f"JSON 路径不存在：{path}")
            cur = cur[part]
        elif isinstance(cur, list):
            try:
                cur = cur[int(part)]
            except (ValueError, IndexError) as exc:
                raise ValueError(f"JSON 路径不存在：{path}") from exc
        else:
            raise ValueError(f"JSON 路径无法继续：{path}")
    return cur


def _records_to_frame(data: Any) -> pd.DataFrame:
    if isinstance(data, list):
        if not data:
            return pd.DataFrame()
        if all(isinstance(x, dict) for x in data):
            return pd.json_normalize(data)
        return pd.DataFrame({"value": data})
    if isinstance(data, dict):
        # 常见 API 包装：{data:[...]} / {items:[...]} / {results:[...]}
        for key in ("data", "items", "results", "records", "rows"):
            value = data.get(key)
            if isinstance(value, list):
                return _records_to_frame(value)
        return pd.json_normalize([data])
    return pd.DataFrame({"value": [data]})


def _read_file(conn: dict) -> pd.DataFrame:
    cfg = conn.get("config") or {}
    path = Path(str(cfg.get("path", ""))).expanduser()
    if not path.exists():
        raise ValueError(f"文件不存在：{path}")
    header_row = int(cfg.get("header_row") or 1)
    if conn.get("type") == "excel":
        sheet = cfg.get("sheet") or None
        df, _ = read_table(path, sheet=sheet, header_row=header_row)
    else:
        df, _ = read_table(path, header_row=header_row)
    return df


def _read_sqlite(conn: dict) -> pd.DataFrame:
    cfg = conn.get("config") or {}
    path = Path(str(cfg.get("path", ""))).expanduser()
    if not path.exists():
        raise ValueError(f"数据库文件不存在：{path}")
    query = str(cfg.get("query", "")).strip()
    uri = f"file:{path.as_posix()}?mode=ro"
    with sqlite3.connect(uri, uri=True) as db:
        return pd.read_sql_query(query, db)


def _read_api(conn: dict) -> pd.DataFrame:
    cfg = conn.get("config") or {}
    import requests
    headers = _as_json(cfg.get("headers"), "请求头")
    params = _as_json(cfg.get("params"), "查询参数")
    body = _as_json(cfg.get("body"), "POST Body") if cfg.get("body") else None
    if not isinstance(headers, dict):
        raise ValueError("请求头必须是 JSON 对象")
    if not isinstance(params, dict):
        raise ValueError("查询参数必须是 JSON 对象")
    method = str(cfg.get("method") or "GET").upper()
    timeout = max(1, int(cfg.get("timeout") or 30))
    try:
        resp = requests.request(
            method, str(cfg.get("url", "")), headers=headers, params=params,
            json=body if method != "GET" else None, timeout=timeout,
        )
        resp.raise_for_status()
        data = resp.json()
    except Exception as exc:
        raise ValueError(f"API 请求失败：{exc}") from exc
    data = _pick_path(data, str(cfg.get("records_path") or ""))
    return _records_to_frame(data)


def _read_odbc(conn: dict) -> pd.DataFrame:
    try:
        import pyodbc  # type: ignore
    except ImportError as exc:
        raise ValueError("未安装 pyodbc；如需 ODBC，请运行 pip install pyodbc") from exc
    cfg = conn.get("config") or {}
    query = str(cfg.get("query", "")).strip()
    try:
        with pyodbc.connect(str(cfg.get("connection_string", "")), timeout=30) as db:
            return pd.read_sql_query(query, db)
    except Exception as exc:
        raise ValueError(f"ODBC 查询失败：{exc}") from exc


def run_connection(conn: dict | str) -> pd.DataFrame:
    """执行连接并返回 DataFrame。传入 id 或连接字典。"""
    item = get_connection(conn) if isinstance(conn, str) else conn
    ctype = item.get("type")
    try:
        if ctype in ("csv", "excel"):
            df = _read_file(item)
        elif ctype == "sqlite":
            df = _read_sqlite(item)
        elif ctype == "api":
            df = _read_api(item)
        elif ctype == "odbc":
            df = _read_odbc(item)
        else:
            raise ValueError("不支持的连接类型")
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"读取连接失败：{exc}") from exc

    limit = int((item.get("config") or {}).get("limit") or 0)
    if limit > 0:
        df = df.head(limit).copy()
    if df is None:
        df = pd.DataFrame()
    df.columns = [str(c) for c in df.columns]
    return df


def test_connection(item: dict, preview_rows: int = 12) -> dict:
    try:
        df = run_connection(item)
        return {
            "ok": True,
            "rows": int(len(df)),
            "columns": [str(c) for c in df.columns],
            "preview": {
                "name": "连接预览",
                "columns": [str(c) for c in df.columns],
                "rows": [[_json_cell(v) for v in row] for row in df.head(preview_rows).itertuples(index=False, name=None)],
                "row_count": int(min(len(df), preview_rows)),
            },
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def _json_cell(value: Any) -> Any:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return value.isoformat(sep=" ")
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)
