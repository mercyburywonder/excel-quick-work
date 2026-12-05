"""表格读取、工作表发现与轻量类型推断。"""
from __future__ import annotations

import csv
import io
import re
from pathlib import Path
from typing import Any

import pandas as pd

from .utils import is_text_series, safe_name

ID_HINTS = ("id", "code", "no", "number", "编号", "代码", "序号", "电话", "手机", "邮编", "账号")
DATE_HINTS = ("date", "time", "日期", "时间", "月份", "年月", "dt")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    seen: dict[str, int] = {}
    cols = []
    for i, c in enumerate(df.columns):
        name = str(c).replace("\n", " ").replace("\r", " ").strip()
        if not name or name.lower().startswith("unnamed:"):
            name = f"列_{i + 1}"
        name = re.sub(r"\s+", " ", name)
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 0
        cols.append(name)
    df.columns = cols
    return df


def _is_id_like(name: str) -> bool:
    low = name.lower().strip()
    return any(h in low for h in ID_HINTS)


def infer_types(df: pd.DataFrame) -> pd.DataFrame:
    """把明显的数值/日期文本列转成数值/日期；ID 类列保持文本。"""
    out = df.copy()
    for c in out.columns:
        s = out[c]
        if not is_text_series(s):
            continue
        raw = s.astype(str).str.strip()
        non_empty = raw[~raw.isin(["", "nan", "None", "NaN", "NULL", "null", "-"])]
        if len(non_empty) == 0:
            continue
        name = str(c)
        # 数值
        if not _is_id_like(name):
            cleaned = (non_empty.str.replace(",", "", regex=False)
                       .str.replace("¥", "", regex=False).str.replace("￥", "", regex=False))
            pct = cleaned.str.endswith("%")
            core = cleaned.str.rstrip("%")
            numeric_ratio = pd.to_numeric(core, errors="coerce").notna().mean()
            if numeric_ratio >= 0.98:
                conv = pd.to_numeric(raw.str.replace(",", "", regex=False)
                                     .str.replace("¥", "", regex=False)
                                     .str.replace("￥", "", regex=False)
                                     .str.rstrip("%").replace({"": None}), errors="coerce")
                if pct.mean() > 0.5:
                    conv = conv / 100.0
                out[c] = conv
                continue
        # 日期
        hint = any(h in name.lower() for h in DATE_HINTS)
        sample = non_empty.head(80)
        looks_date = sample.str.contains(r"[-/年月]", regex=True).mean() > 0.6
        if hint or looks_date:
            try:
                parsed = pd.to_datetime(raw.replace({"": None}), errors="coerce", format="mixed")
                if parsed.notna().mean() >= 0.9:
                    out[c] = parsed
            except Exception:
                pass
    return out


def _sniff_sep(sample: str) -> str:
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except Exception:
        return ","


def read_table(path: str | Path, sheet: str | int | None = None,
               header_row: int = 1) -> tuple[pd.DataFrame, dict[str, Any]]:
    """读取 CSV/XLSX/XLS，返回 DataFrame 与元信息。header_row 从 1 开始。"""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在：{p}")
    ext = p.suffix.lower()
    meta: dict[str, Any] = {"path": str(p), "filename": p.name, "size": p.stat().st_size}
    encoding = None
    if ext in (".xlsx", ".xlsm", ".xls"):
        xls = pd.ExcelFile(p, engine=None)
        sheets = [str(s) for s in xls.sheet_names]
        meta["sheets"] = sheets
        if sheet is None:
            sheet = sheets[0]
        if isinstance(sheet, int):
            sheet = sheets[sheet]
        if str(sheet) not in sheets:
            raise ValueError(f"工作表不存在：{sheet}；可选：{', '.join(sheets)}")
        df = pd.read_excel(p, sheet_name=str(sheet), header=max(0, header_row - 1))
        meta["sheet"] = str(sheet)
    else:
        last_err = None
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "latin1"):
            try:
                with p.open("r", encoding=enc, errors="strict", newline="") as f:
                    sample = f.read(65536)
                sep = _sniff_sep(sample)
                df = pd.read_csv(p, encoding=enc, sep=sep, header=max(0, header_row - 1),
                                 skip_blank_lines=True, on_bad_lines="skip")
                encoding = enc
                meta["separator"] = sep
                break
            except Exception as exc:  # noqa: BLE001
                last_err = exc
        else:
            raise ValueError(f"无法识别文件编码：{last_err}")

    df = normalize_columns(df)
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    meta["encoding"] = encoding
    meta["rows_raw"] = int(len(df))
    meta["columns_raw"] = int(len(df.columns))
    df = infer_types(df)
    meta["dtypes"] = {str(c): str(t) for c, t in df.dtypes.items()}
    meta["rows"] = int(len(df))
    meta["columns"] = int(len(df.columns))
    return df, meta


def list_sheets(path: str | Path) -> list[str]:
    p = Path(path)
    if p.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
        return []
    return [str(s) for s in pd.ExcelFile(p).sheet_names]


def dataframe_to_csv_bytes(df: pd.DataFrame) -> bytes:
    buf = io.StringIO()
    df.to_csv(buf, index=False)
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def dataset_summary(df: pd.DataFrame, name: str, meta: dict | None = None) -> dict:
    meta = meta or {}
    return {
        "name": name,
        "rows": int(len(df)),
        "columns": int(len(df.columns)),
        "column_names": [str(c) for c in df.columns],
        "dtypes": {str(c): str(t) for c, t in df.dtypes.items()},
        "size": meta.get("size"),
        "filename": meta.get("filename", name),
        "sheet": meta.get("sheet"),
        "sheets": meta.get("sheets", []),
        "encoding": meta.get("encoding"),
    }


def save_upload(raw: bytes, filename: str, upload_dir: str | Path) -> Path:
    d = Path(upload_dir)
    d.mkdir(parents=True, exist_ok=True)
    stem = safe_name(Path(filename).stem)
    ext = Path(filename).suffix.lower() or ".csv"
    path = d / f"{stem}{ext}"
    n = 1
    while path.exists():
        path = d / f"{stem}_{n}{ext}"
        n += 1
    path.write_bytes(raw)
    return path
