"""多表模型：关系连接、星型模型与本地 SQLite 查询。"""
from __future__ import annotations

import re
import sqlite3
from pathlib import Path
from typing import Any

import pandas as pd

from .utils import table, to_jsonable


def _key_pair(left: pd.Series, right: pd.Series) -> tuple[pd.Series, pd.Series]:
    if left.dtype == right.dtype:
        return left, right
    # 一边数字一边文本时统一转文本，避免 merge 直接报错
    return left.astype(str), right.astype(str)


_KEY_NAME = re.compile(r"(^id$|_id$|^id_|_key$|^key$|_code$|^code$)", re.IGNORECASE)


def infer_relationships(tables: dict[str, pd.DataFrame]) -> tuple[list[dict], str]:
    """从同名列推断事实表 / 维表关系。

    只考虑 id / key / code 类同名键，且一端键值基本唯一、另一端覆盖率足够高。
    """
    names = list(tables)
    if len(names) < 2:
        return [], names[0] if names else ""
    sizes = {n: len(tables[n]) for n in names}
    candidates = []
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            a_cols = {str(c).lower(): str(c) for c in tables[a].columns}
            b_cols = {str(c).lower(): str(c) for c in tables[b].columns}
            for low in sorted(set(a_cols) & set(b_cols)):
                if not _KEY_NAME.search(low):
                    continue
                ca, cb = a_cols[low], b_cols[low]
                da, db = tables[a][ca], tables[b][cb]
                if da.dropna().empty or db.dropna().empty:
                    continue
                ua = da.nunique(dropna=True) / max(1, len(da))
                ub = db.nunique(dropna=True) / max(1, len(db))
                if ua >= 0.98 and ub >= 0.98:
                    # 两边都唯一：小表当维表
                    if sizes[a] <= sizes[b]:
                        fact, dim, fc, dc = b, a, cb, ca
                    else:
                        fact, dim, fc, dc = a, b, ca, cb
                elif ua >= 0.98 and ub < 0.98:
                    dim, fact, dc, fc = a, b, ca, cb
                elif ub >= 0.98 and ua < 0.98:
                    dim, fact, dc, fc = b, a, cb, ca
                else:
                    continue
                if sizes[dim] > sizes[fact]:
                    continue
                dim_keys = set(tables[dim][dc].dropna().astype(str))
                fact_keys = tables[fact][fc].dropna().astype(str)
                if not dim_keys or fact_keys.empty:
                    continue
                overlap = fact_keys.isin(dim_keys).mean()
                if overlap < 0.5:
                    continue
                score = overlap * 2.0 + (1.0 if low.endswith("_id") else 0.4)
                candidates.append({
                    "left_table": fact, "left_col": fc,
                    "right_table": dim, "right_col": dc,
                    "how": "left", "score": round(float(score), 3),
                    "match_rate": round(float(overlap), 3),
                    "dimension_rows": int(sizes[dim]),
                })
    # 同一对表只保留最佳键
    best = {}
    for c in candidates:
        key = (c["left_table"], c["right_table"])
        if key not in best or c["score"] > best[key]["score"]:
            best[key] = c
    rels = sorted(best.values(), key=lambda x: (-x["score"], -x["dimension_rows"]))
    for r in rels:
        r.pop("score", None)
        r.pop("dimension_rows", None)
    base = max(names, key=lambda n: sizes[n])
    return rels[:8], base


def join_tables(tables: dict[str, pd.DataFrame], relationships: list[dict],
                base: str | None = None) -> tuple[pd.DataFrame, list[dict]]:
    """按关系顺序把维表连接到事实表。

    relationships: [{left_table,left_col,right_table,right_col,how}]
    """
    if not tables:
        raise ValueError("没有可连接的数据表")
    if not relationships:
        raise ValueError("至少配置一条表间关系")
    names = list(tables)
    base = base or relationships[0].get("left_table") or names[0]
    if base not in tables:
        raise ValueError(f"主表不存在：{base}")
    out = tables[base].copy()
    logs = []
    used = set()
    for rel in relationships:
        lt, rt = rel.get("left_table"), rel.get("right_table")
        lc, rc = rel.get("left_col"), rel.get("right_col")
        how = rel.get("how", "left")
        if not all([lt, rt, lc, rc]):
            raise ValueError("关系缺少表名或字段名")
        if lt not in tables or rt not in tables:
            raise ValueError(f"关系引用了不存在的表：{lt} / {rt}")
        if lt in used and rt in used:
            continue
        # 决定哪张表还在主结果里
        if lt == base:
            left_df, right_df = out, tables[rt]
            left_key, right_key = lc, rc
            right_name = rt
        elif rt == base:
            left_df, right_df = out, tables[lt]
            left_key, right_key = rc, lc
            right_name = lt
        elif lt in out.columns.get_level_values(0) if isinstance(out.columns, pd.MultiIndex) else lt in tables:
            # 兼容按表名加前缀的宽表；当前实现不启用
            left_df, right_df = out, tables[rt]
            left_key, right_key = lc, rc
            right_name = rt
        else:
            continue
        if left_key not in left_df.columns or right_key not in right_df.columns:
            raise ValueError(f"关系字段不存在：{left_key} / {right_key}")
        before = len(left_df)
        lk, rk = _key_pair(left_df[left_key], right_df[right_key])
        left_tmp = left_df.copy()
        right_tmp = right_df.copy()
        left_tmp["__join_key__"] = lk.values
        right_tmp["__join_key__"] = rk.values
        # 维表键去重，避免多对多放大
        right_tmp = right_tmp.drop_duplicates(subset=["__join_key__"])
        matched = right_tmp["__join_key__"].isin(set(left_tmp["__join_key__"].dropna())).sum()
        right_cols = [c for c in right_tmp.columns if c != "__join_key__"]
        overlap = [c for c in right_cols if c in left_tmp.columns]
        merged = left_tmp.merge(right_tmp, on="__join_key__", how=how,
                                suffixes=("", f"_{right_name}"))
        merged = merged.drop(columns=["__join_key__"])
        out = merged
        used.add(lt); used.add(rt)
        logs.append({
            "left_table": lt, "right_table": rt, "left_col": lc, "right_col": rc, "how": how,
            "rows_before": before, "rows_after": len(out),
            "right_rows": len(right_df), "matched_keys": int(matched),
            "overlap_columns": overlap,
        })
    if not logs:
        raise ValueError("关系未命中主表，无法连接；请把事实表放在第一条关系左侧")
    return out, logs


def build_sqlite(tables: dict[str, pd.DataFrame], path: str | Path) -> dict:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    if p.exists():
        p.unlink()
    conn = sqlite3.connect(p)
    try:
        info = {}
        for name, df in tables.items():
            safe = re.sub(r"\W+", "_", name).strip("_") or "table"
            df.to_sql(safe, conn, index=False, if_exists="replace")
            info[safe] = {"rows": len(df), "columns": [str(c) for c in df.columns]}
        conn.commit()
    finally:
        conn.close()
    return {"path": str(p), "tables": info}


ALLOWED_SQL = re.compile(r"^\s*(select|with)\b", re.IGNORECASE)
FORBIDDEN = re.compile(r"\b(insert|update|delete|drop|alter|create|attach|detach|pragma|vacuum|replace)\b",
                       re.IGNORECASE)


def run_sql(path: str | Path, sql: str, limit: int = 1000) -> dict:
    sql = (sql or "").strip().rstrip(";")
    if not ALLOWED_SQL.match(sql):
        raise ValueError("只允许 SELECT / WITH 查询")
    if FORBIDDEN.search(sql):
        raise ValueError("查询包含被禁止的写操作关键字")
    if ";" in sql:
        raise ValueError("一次只允许执行一条查询")
    p = Path(path).resolve()
    conn = sqlite3.connect(f"file:{p.as_posix()}?mode=ro", uri=True)
    try:
        cur = conn.execute(sql)
        cols = [d[0] for d in cur.description] if cur.description else []
        rows = cur.fetchmany(max(1, min(limit, 5000)))
        df = pd.DataFrame(rows, columns=cols)
        return {"table": table(df, name="SQL 查询结果"), "returned": len(df),
                "columns": cols}
    finally:
        conn.close()


def schema(path: str | Path) -> list[dict]:
    p = Path(path).resolve()
    conn = sqlite3.connect(f"file:{p.as_posix()}?mode=ro", uri=True)
    try:
        tables = [r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")]
        out = []
        for t in tables:
            cols = [{"name": r[1], "type": r[2]} for r in conn.execute(f'PRAGMA table_info("{t}")')]
            count = conn.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
            out.append({"table": t, "columns": cols, "rows": count})
        return out
    finally:
        conn.close()
