"""把清洗、透视、统计、优化和图表结果导出为多 Sheet 的 Excel 报告。"""
from __future__ import annotations

import json
import math
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
import xlsxwriter

from .utils import fmt_num, to_jsonable
from .security import watermark

ROOT = Path(__file__).resolve().parent.parent
STATIC = ROOT / "app" / "static"

INK = "#0f172a"
MUTED = "#64748b"
BLUE = "#2563eb"
LIGHT = "#eff6ff"
BORDER = "#dbe4f0"
GREEN = "#059669"
AMBER = "#d97706"


def _cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return ""
    if isinstance(v, (dict, list, tuple)):
        return json.dumps(to_jsonable(v), ensure_ascii=False)[:32000]
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.to_pydatetime() if isinstance(v, pd.Timestamp) else v
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        return v[:32000]
    return v


def _chart_url(chart, df=None):
    """图表字段可能是已生成的 URL，也可能是 chart spec。"""
    if isinstance(chart, str) and chart:
        return chart
    if isinstance(chart, dict) and chart:
        if chart.get("url"):
            return chart["url"]
        try:
            from .charts import render
            return render(chart, df if df is not None else pd.DataFrame(),
                          out_dir=STATIC / "generated")
        except Exception:
            return None
    return None


class Report:
    def __init__(self, path: str | Path, title: str = "数据分析报告", theme: dict | None = None):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.wb = xlsxwriter.Workbook(str(self.path), {"nan_inf_to_errors": True})
        self.title = title
        self.theme = theme or {}
        accent = self.theme.get("accent", BLUE)
        self.f = {
            "title": self.wb.add_format({"bold": True, "font_size": 24, "font_color": INK}),
            "subtitle": self.wb.add_format({"font_size": 11, "font_color": MUTED}),
            "h1": self.wb.add_format({"bold": True, "font_size": 15, "font_color": INK}),
            "h2": self.wb.add_format({"bold": True, "font_size": 11, "font_color": INK}),
            "text": self.wb.add_format({"font_size": 10, "font_color": INK, "valign": "top", "text_wrap": True}),
            "muted": self.wb.add_format({"font_size": 9, "font_color": MUTED, "text_wrap": True, "valign": "top"}),
            "accent": self.wb.add_format({"bold": True, "font_size": 10, "font_color": accent}),
            "head": self.wb.add_format({"bold": True, "font_size": 9, "font_color": "#ffffff", "bg_color": accent,
                                        "border": 1, "border_color": BORDER, "align": "center", "valign": "vcenter"}),
            "cell": self.wb.add_format({"font_size": 9, "border": 1, "border_color": BORDER, "valign": "top"}),
            "num": self.wb.add_format({"font_size": 9, "border": 1, "border_color": BORDER, "num_format": "#,##0.00"}),
            "pct": self.wb.add_format({"font_size": 9, "border": 1, "border_color": BORDER, "num_format": "0.0%"}),
            "int": self.wb.add_format({"font_size": 9, "border": 1, "border_color": BORDER, "num_format": "#,##0"}),
            "wrap": self.wb.add_format({"font_size": 9, "border": 1, "border_color": BORDER, "text_wrap": True,
                                        "valign": "top"}),
            "kpi": self.wb.add_format({"bold": True, "font_size": 18, "font_color": accent}),
            "kpilabel": self.wb.add_format({"font_size": 9, "font_color": MUTED}),
            "link": self.wb.add_format({"font_size": 11, "font_color": accent, "underline": 1}),
            "ok": self.wb.add_format({"font_size": 9, "font_color": GREEN}),
            "warn": self.wb.add_format({"font_size": 9, "font_color": AMBER}),
        }
        self.sheets: dict[str, Any] = {}

    def sheet(self, name: str, tab_color: str | None = None):
        ws = self.wb.add_worksheet(name[:31])
        ws.hide_gridlines(2)
        ws.set_default_row(18)
        if tab_color:
            ws.set_tab_color(tab_color)
        self.sheets[name] = ws
        return ws

    def title_block(self, ws, title: str, subtitle: str = "", row: int = 0, width: int = 8):
        ws.set_row(row, 34)
        ws.merge_range(row, 0, row, width, title, self.f["title"])
        if subtitle:
            ws.merge_range(row + 1, 0, row + 1, width, subtitle, self.f["subtitle"])
        ws.set_row(row + 1, 20)

    def section(self, ws, row: int, title: str, subtitle: str = "", width: int = 8) -> int:
        ws.set_row(row, 24)
        ws.merge_range(row, 0, row, width, title, self.f["h1"])
        row += 1
        if subtitle:
            ws.merge_range(row, 0, row, width, subtitle, self.f["muted"])
            row += 1
        return row

    def kpis(self, ws, row: int, items: list[tuple[str, Any]], cols: int = 4) -> int:
        for i, (label, value) in enumerate(items):
            c = (i % cols) * 2
            r = row + (i // cols) * 2
            ws.merge_range(r, c, r, c + 1, label, self.f["kpilabel"])
            ws.merge_range(r + 1, c, r + 1, c + 1, value, self.f["kpi"])
        return row + ((len(items) + cols - 1) // cols) * 2 + 1

    def table(self, ws, row: int, headers: list[str], rows: list[list], col: int = 0,
              widths: list[int] | None = None, max_rows: int | None = None, wrap_cols: set[int] | None = None) -> int:
        wrap_cols = wrap_cols or set()
        for j, h in enumerate(headers):
            ws.write(row, col + j, str(h), self.f["head"])
        if widths:
            for j, w in enumerate(widths):
                ws.set_column(col + j, col + j, w)
        n = 0
        for r in rows:
            if max_rows is not None and n >= max_rows:
                break
            for j, v in enumerate(r[:len(headers)]):
                v = _cell(v)
                fmt = self.f["wrap"] if j in wrap_cols else (self.f["num"] if isinstance(v, float) else
                                                            self.f["int"] if isinstance(v, int) and not isinstance(v, bool) else
                                                            self.f["cell"])
                if isinstance(v, (datetime, date)):
                    ws.write_datetime(row + 1 + n, col + j, v, self.f["cell"])
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    ws.write_number(row + 1 + n, col + j, v, fmt)
                else:
                    ws.write(row + 1 + n, col + j, v, fmt)
            n += 1
        if n:
            ws.autofilter(row, col, row + n, col + len(headers) - 1)
            ws.freeze_panes(row + 1, col)
        return row + n + 2

    def metrics(self, ws, row: int, data, col: int = 0) -> int:
        if isinstance(data, dict):
            items = list(data.items())
        else:
            items = [(str(x.get("label", x.get("name", ""))), x.get("value")) for x in (data or [])]
        for k, v in items:
            ws.write(row, col, str(k), self.f["muted"])
            vv = _cell(v)
            if isinstance(vv, (int, float)) and not isinstance(vv, bool):
                ws.write_number(row, col + 1, vv, self.f["num"])
            else:
                ws.write(row, col + 1, vv, self.f["wrap"])
            row += 1
        return row + 1

    def image(self, ws, row: int, url: str | None, col: int = 0, scale: float = 0.62) -> int:
        if not url:
            return row
        p = STATIC / url.replace("/static/", "", 1)
        if p.exists():
            ws.insert_image(row, col, str(p), {"x_scale": scale, "y_scale": scale})
            return row + 16
        return row

    def close(self):
        mark = watermark()
        if mark:
            for ws in self.wb.worksheets():
                try:
                    ws.set_footer(f"&L{mark}&R第 &P 页 / 共 &N 页")
                except Exception:
                    pass
        self.wb.close()
        return self.path


def export_report(path: str | Path, *, title: str, dataset_name: str, profile: dict | None = None,
                  cleaning: dict | None = None, preview: pd.DataFrame | None = None,
                  pivot: dict | None = None, stats_results: list[dict] | None = None,
                  optimize: list[dict] | None = None, charts: list[dict] | None = None,
                  model: dict | None = None, sql: dict | None = None,
                  notes: list[str] | None = None, theme: dict | None = None,
                  kpis: list[tuple[str, str]] | None = None) -> Path:
    r = Report(path, title, theme=theme)
    ws = r.sheet("封面", "#2563eb")
    ws.hide_gridlines(2)
    ws.set_column("A:A", 3)
    ws.set_column("B:H", 16)
    r.title_block(ws, title, f"{dataset_name} · 生成于 {datetime.now():%Y-%m-%d %H:%M}", row=1, width=7)
    row = 5
    q = profile or {}
    cover_kpis = kpis or [
        ("数据行数", f"{len(preview):,}" if preview is not None else "—"),
        ("字段数", f"{preview.shape[1]}" if preview is not None else "—"),
        ("质量评分", f"{q.get('quality_score', q.get('score', '—'))}"),
        ("质量等级", q.get("grade", "—")),
    ]
    row = r.kpis(ws, row, cover_kpis, cols=4)
    row += 1
    ws.write(row, 1, "报告导航", r.f["h1"]); row += 1
    nav = [("数据体检", "数据体检", "缺失、重复、类型、异常值"),
           ("清洗记录", "清洗记录", "每一步处理与前后变化"),
           ("数据透视", "数据透视", "多维汇总与占比"),
           ("统计分析", "统计分析", "假设检验、回归、聚类等"),
           ("优化模拟", "优化模拟", "线性/整数/非线性/蒙特卡洛"),
           ("可视化", "可视化", "主题化图表"),
           ("数据明细", "数据明细", "清洗后的前 2000 行")]
    for name, sheet, desc in nav:
        ws.write_url(row, 1, f"internal:'{sheet}'!A1", r.f["link"], name)
        ws.write(row, 2, desc, r.f["muted"])
        row += 1
    if notes:
        row += 1
        ws.write(row, 1, "说明", r.f["h2"]); row += 1
        for n in notes[:10]:
            ws.merge_range(row, 1, row, 6, str(n), r.f["muted"])
            row += 1
    ws.set_row(row + 2, 8)
    ws.merge_range(row + 3, 1, row + 3, 6,
                   "本报告由 Excel 数据工作台生成；数据仅在本机处理。", r.f["muted"])

    # 数据体检
    if profile:
        ws = r.sheet("数据体检", "#0ea5e9")
        ws.set_column("A:A", 3); ws.set_column("B:B", 20); ws.set_column("C:H", 15)
        ws.merge_range("B2:H2", "数据体检", r.f["title"])
        ws.write("B4", "质量评分", r.f["muted"]); ws.write("C4", q.get("quality_score", q.get("score", "—")), r.f["kpi"])
        ws.write("B5", "等级", r.f["muted"]); ws.write("C5", q.get("grade", "—"), r.f["cell"])
        row = 7
        if profile.get("issues"):
            ws.write(row, 1, "发现的问题", r.f["h2"]); row += 1
            for it in profile["issues"][:20]:
                text = it.get("message") if isinstance(it, dict) else str(it)
                ws.merge_range(row, 1, row, 7, f"• {text}", r.f["warn"]); row += 1
            row += 1
        if profile.get("suggestions"):
            ws.write(row, 1, "建议动作", r.f["h2"]); row += 1
            for it in profile["suggestions"][:20]:
                text = it.get("label") if isinstance(it, dict) else str(it)
                ws.merge_range(row, 1, row, 7, f"• {text}", r.f["muted"]); row += 1
            row += 1
        cols = profile.get("columns") or []
        if cols:
            headers = ["字段", "类型", "缺失率", "唯一值", "最小", "最大", "均值", "异常值"]
            rows = []
            for c in cols:
                rows.append([c.get("column"), c.get("kind") or c.get("dtype"),
                             f"{c.get('missing_pct', 0) or 0:.1f}%",
                             c.get("unique"),
                             c.get("min"), c.get("max"), c.get("mean"), c.get("outliers")])
            row = r.table(ws, row, headers, rows, col=1,
                          widths=[20, 10, 10, 10, 12, 12, 12, 10])

    # 清洗记录
    if cleaning:
        ws = r.sheet("清洗记录", "#14b8a6")
        ws.set_column("A:A", 3); ws.set_column("B:B", 6); ws.set_column("C:C", 24); ws.set_column("D:H", 24)
        ws.merge_range("B2:H2", "清洗记录", r.f["title"])
        row = 4
        st = cleaning.get("stats") or {}
        row = r.kpis(ws, row, [("原始行数", st.get("rows_before", "—")),
                               ("清洗后行数", st.get("rows_after", "—")),
                               ("删除行数", st.get("rows_removed", "—")),
                               ("处理步骤", len(cleaning.get("log") or []))], cols=4)
        logs = cleaning.get("log") or []
        if logs:
            headers = ["#", "步骤", "字段", "说明", "影响行数"]
            rows = []
            for i, x in enumerate(logs):
                delta = (x.get("rows_after", 0) or 0) - (x.get("rows_before", 0) or 0)
                rows.append([i + 1, x.get("step") or x.get("action"), x.get("column", "—"),
                             x.get("detail", ""), delta if delta else "—"])
            row = r.table(ws, row, headers, rows, col=1, widths=[5, 22, 16, 40, 12])
        if preview is not None and not preview.empty:
            row += 1
            ws.write(row, 1, "清洗后预览（前 20 行）", r.f["h2"]); row += 1
            pv = preview.head(20)
            row = r.table(ws, row, [str(c) for c in pv.columns],
                          pv.astype(object).where(pd.notna(pv), None).values.tolist(), col=1,
                          widths=[14] * min(len(pv.columns), 10), max_rows=20)

    # 数据透视
    if pivot:
        ws = r.sheet("数据透视", "#f59e0b")
        ws.set_column("A:A", 3)
        ws.merge_range("B2:J2", pivot.get("title", "数据透视"), r.f["title"])
        row = 4
        m = pivot.get("metrics") or {}
        row = r.kpis(ws, row, [("行维度", " / ".join(pivot.get("rows") or []) or "—"),
                               ("列维度", " / ".join(pivot.get("cols") or []) or "—"),
                               ("值字段", " / ".join(pivot.get("values") or []) or "—"),
                               ("聚合", pivot.get("aggfunc", "—"))], cols=4)
        data = (pivot.get("table") or {}).get("rows") or []
        cols = (pivot.get("table") or {}).get("columns") or []
        if cols:
            row = r.table(ws, row, cols, data, col=1, widths=[16] * min(len(cols), 12))
        if m:
            row += 1
            ws.write(row, 1, "关键指标", r.f["h2"]); row += 1
            row = r.metrics(ws, row, m, col=1)
        row = r.image(ws, row, _chart_url(pivot.get("chart_url") or pivot.get("chart"), preview), col=1)

    # 统计分析
    if stats_results:
        ws = r.sheet("统计分析", "#8b5cf6")
        ws.set_column("A:A", 3); ws.set_column("B:B", 24); ws.set_column("C:H", 18)
        ws.merge_range("B2:H2", "统计分析", r.f["title"])
        row = 4
        for res in stats_results:
            ws.write(row, 1, res.get("label") or res.get("method"), r.f["h1"]); row += 1
            if res.get("interpretation"):
                ws.merge_range(row, 1, row, 7, str(res["interpretation"]), r.f["text"])
                ws.set_row(row, max(20, min(80, len(str(res["interpretation"])) // 2)))
                row += 1
            if res.get("metrics"):
                row = r.metrics(ws, row, res["metrics"], col=1)
            for tbl in res.get("tables") or []:
                if tbl.get("name"):
                    ws.write(row, 1, tbl["name"], r.f["h2"]); row += 1
                row = r.table(ws, row, [str(c) for c in (tbl.get("columns") or [])],
                              tbl.get("rows") or [], col=1, widths=[16] * 8)
            row = r.image(ws, row, _chart_url(res.get("chart_url") or res.get("chart"), preview), col=1)
            row += 2

    # 优化模拟
    if optimize:
        ws = r.sheet("优化模拟", "#ef4444")
        ws.set_column("A:A", 3); ws.set_column("B:B", 26); ws.set_column("C:H", 18)
        ws.merge_range("B2:H2", "优化与模拟", r.f["title"])
        row = 4
        for res in optimize:
            ws.write(row, 1, res.get("label") or res.get("model"), r.f["h1"]); row += 1
            if res.get("interpretation"):
                ws.merge_range(row, 1, row, 7, str(res["interpretation"]), r.f["text"])
                row += 1
            if res.get("metrics"):
                row = r.metrics(ws, row, res["metrics"], col=1)
            for tbl in res.get("tables") or []:
                if tbl.get("name"):
                    ws.write(row, 1, tbl["name"], r.f["h2"]); row += 1
                row = r.table(ws, row, [str(c) for c in (tbl.get("columns") or [])],
                              tbl.get("rows") or [], col=1, widths=[16] * 8)
            row = r.image(ws, row, _chart_url(res.get("chart_url") or res.get("chart"), preview), col=1)
            row += 2

    # 可视化
    if charts:
        ws = r.sheet("可视化", "#ec4899")
        ws.set_column("A:A", 3); ws.set_column("B:H", 16)
        ws.merge_range("B2:H2", "可视化图表", r.f["title"])
        row = 4
        for i, c in enumerate(charts):
            if c.get("title"):
                ws.merge_range(row, 1, row, 7, c["title"], r.f["h2"])
                row += 1
            row = r.image(ws, row, _chart_url(c.get("chart") or c.get("url") or c.get("path") or c, preview),
                          col=1, scale=0.6)
            row += 1

    # 多表模型
    if model:
        ws = r.sheet("多表模型", "#0ea5e9")
        ws.set_column("A:A", 3); ws.set_column("B:B", 22); ws.set_column("C:H", 18)
        ws.merge_range("B2:H2", "多表模型", r.f["title"])
        row = 4
        if model.get("relationships"):
            ws.write(row, 1, "表间关系", r.f["h2"]); row += 1
            rows = [[x.get("left_table"), x.get("left_col"), "→", x.get("right_table"), x.get("right_col"),
                     x.get("how", "left"), x.get("matched_keys", "")] for x in model["relationships"]]
            row = r.table(ws, row, ["左表", "左字段", "", "右表", "右字段", "连接方式", "匹配键"], rows,
                          col=1, widths=[18, 14, 3, 18, 14, 10, 10])
        if model.get("join_logs"):
            ws.write(row, 1, "连接日志", r.f["h2"]); row += 1
            logs = [[x.get("left_table"), x.get("right_table"), x.get("rows_before"), x.get("rows_after"),
                     x.get("matched_keys")] for x in model["join_logs"]]
            row = r.table(ws, row, ["左表", "右表", "连接前", "连接后", "匹配键"], logs, col=1,
                          widths=[18, 18, 10, 10, 10])
        if model.get("schema"):
            ws.write(row, 1, "SQLite 表结构", r.f["h2"]); row += 1
            rows = [[x["table"], len(x["columns"]), x["rows"]] for x in model["schema"]]
            row = r.table(ws, row, ["表", "字段数", "行数"], rows, col=1, widths=[24, 10, 10])

    if sql:
        ws = r.sheet("SQL查询", "#84cc16")
        ws.set_column("A:A", 3); ws.set_column("B:H", 18)
        ws.merge_range("B2:H2", "SQL 查询", r.f["title"])
        ws.merge_range("B4:H4", sql.get("query", ""), r.f["muted"])
        tbl = sql.get("table") or {}
        row = r.table(ws, 6, [str(c) for c in (tbl.get("columns") or [])], tbl.get("rows") or [],
                      col=1, widths=[16] * 10, max_rows=1000)

    # 数据明细
    if preview is not None and not preview.empty:
        ws = r.sheet("数据明细", "#64748b")
        ws.set_column("A:A", 3)
        ws.merge_range("B2:H2", "数据明细（前 2000 行）", r.f["title"])
        cols = [str(c) for c in preview.columns]
        rows = preview.head(2000).astype(object).where(pd.notna(preview), None).values.tolist()
        r.table(ws, 4, cols, rows, col=1, widths=[14] * min(len(cols), 12))

    return r.close()
