"""Build the native Excel 365 workbook for DataForge.

Run with the project Python (pywin32 + Excel 365):
    python builder\\build_template.py

The workbook is built with Excel COM so it can contain real Power Query
queries, a Data Model, an OLAP pivot, native charts and VBA buttons.  The
external CSV sources live next to the workbook in ``data/``; this is required
because model connections created from a workbook table hang in Excel COM.
"""
from __future__ import annotations

import json
import os
import sys
import time
import winreg
from datetime import datetime
from pathlib import Path

import pandas as pd
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "app" / "static" / "template" / "data"
TEMPLATE_DIR = ROOT / "app" / "static" / "template"
TARGET = TEMPLATE_DIR / "Excel数据工作台.xlsm"
ACCESS_KEY = r"Software\Microsoft\Office\16.0\Excel\Security"

# Excel / Office constants
XL_LEFT, XL_CENTER, XL_RIGHT = -4131, -4108, -4152
XL_TOP, XL_BOTTOM, XL_MIDDLE = -4160, -4107, -4108
XL_CONTINUOUS, XL_THIN, XL_NONE = 1, 2, -4142
MSO_TRUE, MSO_FALSE = -1, 0
MSO_SHAPE_ROUNDED_RECTANGLE = 5
MSO_SHAPE_RECTANGLE = 1
MSO_ANCHOR_MIDDLE = 3
XL_LANDSCAPE = 2
XL_PORTRAIT = 1
XL_HIDDEN = 0
PENDING_ACTIONS = []

C = {
    "navy": "#0B1220",
    "navy2": "#111C30",
    "panel": "#16233B",
    "bg": "#F5F7FB",
    "card": "#FFFFFF",
    "text": "#172033",
    "muted": "#64748B",
    "line": "#DCE5F2",
    "accent": "#2F6BFF",
    "accent2": "#00B8A9",
    "green": "#10B981",
    "warn": "#D97706",
    "red": "#DC2626",
    "soft": "#EAF0FF",
    "soft2": "#E7F8F5",
}


def rgb(hex_color: str) -> int:
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r | (g << 8) | (b << 16)


def fill(rng, color: str, pattern: int = 1) -> None:
    rng.Interior.Pattern = pattern
    rng.Interior.Color = rgb(color)


def font(rng, size: float = 10, bold: bool = False, color: str = C["text"],
         name: str = "Microsoft YaHei", italic: bool = False) -> None:
    rng.Font.Name = name
    rng.Font.Size = size
    rng.Font.Bold = MSO_TRUE if bold else MSO_FALSE
    rng.Font.Italic = MSO_TRUE if italic else MSO_FALSE
    rng.Font.Color = rgb(color)


def align(rng, horizontal=XL_LEFT, vertical=XL_MIDDLE, wrap: bool = True,
          indent: int = 0) -> None:
    rng.HorizontalAlignment = horizontal
    rng.VerticalAlignment = vertical
    rng.WrapText = MSO_TRUE if wrap else MSO_FALSE
    rng.IndentLevel = indent


def border(rng, color: str = C["line"], weight: int = XL_THIN) -> None:
    for idx in range(7, 13):
        b = rng.Borders(idx)
        b.LineStyle = XL_CONTINUOUS
        b.Weight = weight
        b.Color = rgb(color)


def merge(ws, address: str, text: str = "", *, size: float = 10, bold: bool = False,
          color: str = C["text"], bg: str | None = None, horizontal=XL_LEFT,
          vertical=XL_MIDDLE, wrap: bool = True) -> object:
    rng = ws.Range(address)
    if rng.MergeCells:
        rng.UnMerge()
    rng.Merge()
    if bg:
        fill(rng, bg)
    rng.Value = text
    font(rng, size, bold, color)
    align(rng, horizontal, vertical, wrap)
    return rng


def set_widths(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.Columns(col).ColumnWidth = width


def text_box(ws, left: float, top: float, width: float, height: float, text: str,
             *, bg: str = C["card"], fg: str = C["text"], size: float = 10,
             bold: bool = False, line: str | None = C["line"], macro: str | None = None,
             align_h=XL_LEFT, name: str | None = None):
    shape = ws.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECTANGLE, left, top, width, height)
    if name:
        shape.Name = name
    shape.Fill.ForeColor.RGB = rgb(bg)
    shape.Fill.Transparency = 0
    if line:
        shape.Line.Visible = MSO_TRUE
        shape.Line.ForeColor.RGB = rgb(line)
        shape.Line.Weight = 1
    else:
        shape.Line.Visible = MSO_FALSE
    try:
        shape.Shadow.Visible = MSO_FALSE
    except Exception:
        pass
    tf = shape.TextFrame2
    tf.MarginLeft = 14
    tf.MarginRight = 14
    tf.MarginTop = 8
    tf.MarginBottom = 8
    tf.VerticalAnchor = MSO_ANCHOR_MIDDLE
    tf.WordWrap = MSO_TRUE
    tr = tf.TextRange
    tr.Text = text
    tr.Font.Name = "Microsoft YaHei"
    tr.Font.Size = size
    tr.Font.Bold = MSO_TRUE if bold else MSO_FALSE
    tr.Font.Fill.ForeColor.RGB = rgb(fg)
    para = {XL_LEFT: 1, XL_CENTER: 2, XL_RIGHT: 3}.get(align_h, align_h)
    tr.ParagraphFormat.Alignment = para
    if macro:
        try:
            shape.OnAction = macro
        except Exception:
            PENDING_ACTIONS.append((shape, macro))
    return shape


def band_row(ws, row: int, spans, values, *, header: bool = False,
             height: float = 22, bg: str | None = None) -> None:
    """Write one logical row as merged spans (avoids shared column widths)."""
    for span, value in zip(spans, values):
        parts = span.split(":")
        a, b = parts[0], parts[-1]
        rng = ws.Range(f"{a}{row}:{b}{row}")
        rng.Merge()
        rng.Value = value
        fill(rng, C["navy2"] if header else (bg or C["card"]))
        font(rng, 9, header, "#FFFFFF" if header else C["text"])
        align(rng, XL_LEFT, XL_MIDDLE, True)
        border(rng, "#E6ECF5")
        rng.IndentLevel = 1
    ws.Rows(row).RowHeight = height


def kpi_shape(ws, left, top, width, height, value, label, *, accent=C["accent"]):
    label_shape = text_box(ws, left, top, width, 18, label,
                           bg=C["panel"], fg="#9FB0C9", size=8, bold=False, line=None)
    value_shape = text_box(ws, left, top + 18, width, height - 24, value,
                           bg=C["panel"], fg="#FFFFFF", size=19, bold=True, line=None)
    try:
        label_shape.TextFrame2.MarginTop = 2
        label_shape.TextFrame2.MarginBottom = 0
        label_shape.TextFrame2.VerticalAnchor = MSO_ANCHOR_MIDDLE
    except Exception:
        pass
    bar = ws.Shapes.AddShape(MSO_SHAPE_RECTANGLE, left + 12, top + height - 4, 28, 3)
    bar.Fill.ForeColor.RGB = rgb(accent)
    bar.Line.Visible = MSO_FALSE
    try:
        bar.Shadow.Visible = MSO_FALSE
    except Exception:
        pass
    return value_shape


def header_band(ws, section: str, title: str, subtitle: str, *, last_col="P") -> None:
    ws.Range(f"A1:{last_col}4").Interior.Color = rgb(C["navy"])
    merge(ws, "B2:D2", f"DATAFORGE / {section}", size=8, bold=True, color="#7EA0FF", bg=None)
    merge(ws, "B3:H3", title, size=20, bold=True, color="#FFFFFF", bg=None)
    merge(ws, "B4:K4", subtitle, size=9, color="#9FB0C9", bg=None)
    # accent line
    ws.Rows(5).RowHeight = 4
    ws.Range(f"A5:{last_col}5").Interior.Color = rgb(C["accent"])
    ws.Range(f"A6:{last_col}6").RowHeight = 8


def new_sheet(wb, app, name: str, tab: str = C["accent"]):
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = name
    ws.Tab.Color = rgb(tab)
    ws.Activate()
    app.ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Microsoft YaHei"
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = rgb(C["text"])
    return ws


def write_table(ws, df: pd.DataFrame, start_row: int, start_col: int, *,
                name: str | None = None, style: str = "TableStyleMedium2",
                widths: dict[str, float] | None = None, formats: dict[str, str] | None = None):
    nrows, ncols = df.shape
    values = [list(df.columns)]
    for rec in df.itertuples(index=False, name=None):
        values.append(["" if pd.isna(v) else (v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else v) for v in rec])
    r1, c1 = start_row, start_col
    r2, c2 = start_row + nrows, start_col + ncols - 1
    rng = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
    rng.Value = values
    rng.RowHeight = 20
    header = ws.Range(ws.Cells(r1, c1), ws.Cells(r1, c2))
    fill(header, C["navy2"])
    font(header, 9, True, "#FFFFFF")
    align(header, XL_CENTER, XL_MIDDLE, False)
    body = ws.Range(ws.Cells(r1 + 1, c1), ws.Cells(r2, c2))
    font(body, 9.5, False, C["text"])
    align(body, XL_LEFT, XL_MIDDLE, False)
    border(body, "#E6ECF5")
    # banded rows
    for i in range(nrows):
        if i % 2 == 1:
            ws.Range(ws.Cells(r1 + 1 + i, c1), ws.Cells(r1 + 1 + i, c2)).Interior.Color = rgb("#F8FAFE")
    if name:
        try:
            lo = ws.ListObjects.Add(1, rng, None, 1)
            lo.Name = name
            lo.TableStyle = style
            lo.ShowAutoFilter = True
        except Exception as exc:
            print("listobject skipped", name, exc)
    if widths:
        set_widths(ws, widths)
    if formats:
        for col_name, fmt in formats.items():
            if col_name in df.columns:
                idx = start_col + list(df.columns).index(col_name)
                ws.Range(ws.Cells(r1 + 1, idx), ws.Cells(r2, idx)).NumberFormat = fmt
    return rng


def read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(DATA / name, encoding="utf-8-sig")


def add_chart(ws, source_ws, source_range: str, left: float, top: float,
              width: float, height: float, chart_type: int, title: str,
              color: str = C["accent"], legend: bool = False):
    co = ws.ChartObjects().Add(left, top, width, height)
    ch = co.Chart
    ch.SetSourceData(Source=source_ws.Range(source_range))
    ch.ChartType = chart_type
    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ch.ChartTitle.Font.Name = "Microsoft YaHei"
    ch.ChartTitle.Font.Size = 11
    ch.ChartTitle.Font.Bold = True
    ch.ChartTitle.Font.Color = rgb(C["text"])
    ch.HasLegend = MSO_TRUE if legend else MSO_FALSE
    if legend:
        ch.Legend.Font.Size = 8
        ch.Legend.Position = -4107  # xlBottom
    try:
        ch.ChartArea.Format.Line.Visible = MSO_FALSE
        ch.ChartArea.Format.Fill.ForeColor.RGB = rgb("#FFFFFF")
        ch.PlotArea.Format.Fill.Visible = MSO_FALSE
        ch.Axes(1).HasMajorGridlines = MSO_FALSE
        ch.Axes(2).HasMajorGridlines = MSO_TRUE
        ch.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = rgb("#E8EEF8")
        ch.Axes(1).TickLabels.Font.Size = 8
        ch.Axes(2).TickLabels.Font.Size = 8
        ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = rgb(color)
    except Exception:
        pass
    return ch


def build() -> None:
    sales = read_csv("sales.csv")
    region_dim = read_csv("region.csv")
    product_dim = read_csv("product.csv")
    clean_preview = read_csv("clean_demo.csv")
    meta = json.loads((DATA / "clean_demo_meta.json").read_text(encoding="utf-8"))
    prod = json.loads((DATA / "optimize_production.json").read_text(encoding="utf-8"))
    chart_region = read_csv("chart_region.csv")
    chart_channel = read_csv("chart_channel.csv")
    chart_month = read_csv("chart_month.csv")

    # ---------------------------------------------------------------- VBOM
    had = False
    old = None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ACCESS_KEY, 0, winreg.KEY_READ) as k:
            old, _ = winreg.QueryValueEx(k, "AccessVBOM")
            had = True
    except FileNotFoundError:
        pass
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, ACCESS_KEY, 0, winreg.KEY_SET_VALUE) as k:
        winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, 1)

    app = None
    wb = None
    try:
        app = win32.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False
        app.EnableEvents = False
        wb = app.Workbooks.Add()
        try:
            wb.BuiltinDocumentProperties("Title").Value = "DataForge · Excel 数据工作台"
            wb.BuiltinDocumentProperties("Subject").Value = "数据清洗、透视、Power Query、数据模型、统计、优化与可视化"
            wb.BuiltinDocumentProperties("Author").Value = "DataForge"
            wb.BuiltinDocumentProperties("Comments").Value = "由 builder/build_template.py 生成；数据源位于同目录 data/。"
        except Exception as exc:
            print("doc properties skipped", exc, flush=True)

        # ------------------------------------------------------------ 首页
        cover = wb.Worksheets(1)
        cover.Name = "首页"
        cover.Tab.Color = rgb(C["accent"])
        cover.Activate()
        app.ActiveWindow.DisplayGridlines = False
        cover.Cells.Font.Name = "Microsoft YaHei"
        cover.Cells.Font.Size = 10
        cover.Cells.Font.Color = rgb(C["text"])
        set_widths(cover, {"A": 2, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12,
                           "G": 12, "H": 12, "I": 12, "J": 12, "K": 12, "L": 12,
                           "M": 12, "N": 12, "O": 12, "P": 2})
        cover.Range("A1:P16").Interior.Color = rgb(C["navy"])
        cover.Range("A1:P16").RowHeight = 20
        # decorative soft glow
        merge(cover, "B2:H2", "EXCEL 365 · NATIVE ANALYTICS WORKBENCH", size=8, bold=True,
              color="#7EA0FF")
        merge(cover, "B4:H5", "DataForge", size=34, bold=True, color="#FFFFFF")
        merge(cover, "B7:H7", "把脏表，变成能讲故事的模型。", size=15, bold=True, color="#DCE8FF")
        merge(cover, "B9:H10",
              "数据清洗  /  数据透视  /  Power Query  /  数据模型  /  统计分析  /  优化模拟  /  可视化",
              size=9, color="#9FB0C9")
        merge(cover, "B12:H12", "商业 · 医药 · 互联网 · 通用表格", size=8, color="#7EA0FF")
        kpi_shape(cover, 760, 34, 170, 70, f"¥{sales['revenue'].sum()/10000:,.1f}万", "总销售额", accent=C["accent"])
        kpi_shape(cover, 945, 34, 170, 70, f"{(sales['revenue'].sum()-sales['cost'].sum())/sales['revenue'].sum()*100:.1f}%", "综合毛利率", accent=C["accent2"])
        kpi_shape(cover, 760, 120, 170, 70, f"{len(sales):,}", "订单行数", accent=C["accent"])
        kpi_shape(cover, 945, 120, 170, 70, f"{sales['region'].nunique()}", "区域 / 渠道", accent=C["accent2"])
        # top buttons
        text_box(cover, 760, 215, 170, 30, "刷新全部数据", bg=C["accent"], fg="#FFFFFF",
                 size=9, bold=True, line=None, macro="RefreshWorkbook", align_h=XL_CENTER)
        text_box(cover, 945, 215, 170, 30, "打开 Web 工作台", bg="#1E2E4A", fg="#DCE8FF",
                 size=9, bold=True, line="#33476A", macro="OpenWebWorkbench", align_h=XL_CENTER)
        text_box(cover, 760, 252, 355, 26, "设置数据路径（移动工作簿后点这里）", bg="#1E2E4A", fg="#DCE8FF",
                 size=8.5, bold=True, line="#33476A", macro="ChooseDataFolder", align_h=XL_CENTER)
        cover.Rows(18).RowHeight = 26
        merge(cover, "B18:H18", "工作流导航", size=12, bold=True, color=C["text"])

        nav = [
            ("01", "数据明细", "订单主表与字段字典", "销售明细", "GoSales"),
            ("02", "清洗演示", "脏数据 → 可审计清洗", "清洗演示", "GoClean"),
            ("03", "数据模型", "三表关系与 DAX 度量", "数据模型", "GoModel"),
            ("04", "透视看板", "模型透视 + 切片器", "透视看板", "GoPivot"),
            ("05", "统计分析", "描述 / 相关 / 回归", "统计分析", "GoStats"),
            ("06", "优化模拟", "线性规划 + 蒙特卡洛", "优化模拟", "GoOptimize"),
            ("07", "可视化", "原生图表与主题", "可视化", "GoVisual"),
            ("08", "使用说明", "刷新、扩展与排错", "使用说明", "GoHelp"),
        ]
        for i, (num, title, sub, sheet, macro) in enumerate(nav):
            col = i % 4
            row = i // 4
            left = 24 + col * 285
            top = 360 + row * 105
            shape = text_box(cover, left, top, 270, 88, f"{num}   {title}\n{sub}",
                             bg=C["card"], fg=C["text"], size=11, bold=True,
                             line=C["line"], macro=macro)
            try:
                tr = shape.TextFrame2.TextRange
                tr.Paragraphs(2).Font.Size = 8.5
                tr.Paragraphs(2).Font.Bold = MSO_FALSE
                tr.Paragraphs(2).Font.Fill.ForeColor.RGB = rgb(C["muted"])
            except Exception:
                pass
        merge(cover, "B38:H38", "数据不出本机 · 工作簿与 Python 引擎共用同一套分析口径", size=8, color=C["muted"])
        merge(cover, "B39:H39", "版本 1.0  ·  2026-11-30  ·  Microsoft Excel 365", size=8, color=C["muted"])

        # ------------------------------------------------------------ 销售明细
        ws_sales = new_sheet(wb, app, "销售明细", C["accent"])
        header_band(ws_sales, "01 / DATA", "销售明细", "360 条订单 · 事实表 · 含区域与产品维度键")
        write_table(ws_sales, sales, 7, 2, name="tblSales",
                    widths={"A": 2, "B": 12, "C": 12, "D": 9, "E": 10, "F": 9,
                            "G": 14, "H": 9, "I": 9, "J": 9, "K": 8, "L": 10,
                            "M": 9, "N": 12, "O": 10, "P": 10, "Q": 10, "R": 2},
                    formats={"revenue": "¥#,##0", "cost": "¥#,##0", "unit_price": "¥#,##0.00",
                             "discount": "0.0%", "order_date": "yyyy-mm-dd"})
        ws_sales.Range("B6").Value = "字段说明：region_id / product_id 与区域维表、产品维表建立关系；金额单位为人民币元。"
        font(ws_sales.Range("B6"), 8.5, False, C["muted"])
        ws_sales.Range("A8").Select()
        app.ActiveWindow.FreezePanes = True

        # dimension sheets
        ws_region = new_sheet(wb, app, "区域维表", C["accent2"])
        header_band(ws_region, "01 / DIM", "区域维表", "一端维度表 · region_id 唯一")
        write_table(ws_region, region_dim, 7, 2, name="tblRegion",
                    widths={"A": 2, "B": 12, "C": 14, "D": 14, "E": 2})
        merge(ws_region, "B14:H15", "关系：销售明细[region_id]  →  区域维表[region_id]（多对一）",
              size=10, bold=True, color=C["accent"], bg=C["soft"])
        ws_product = new_sheet(wb, app, "产品维表", C["accent2"])
        header_band(ws_product, "01 / DIM", "产品维表", "一端维度表 · product_id 唯一")
        write_table(ws_product, product_dim, 7, 2, name="tblProduct",
                    widths={"A": 2, "B": 12, "C": 16, "D": 14, "E": 2})
        merge(ws_product, "B22:H23", "关系：销售明细[product_id]  →  产品维表[product_id]（多对一）",
              size=10, bold=True, color=C["accent"], bg=C["soft"])

        # ------------------------------------------------------------ 清洗演示
        ws_clean = new_sheet(wb, app, "清洗演示", C["warn"])
        header_band(ws_clean, "02 / CLEAN", "清洗演示",
                    "脏数据 317 行 → 自动清洗 314 行；每一步均可审计")
        set_widths(ws_clean, {"A": 2, "B": 12, "C": 12, "D": 11, "E": 12, "F": 12,
                              "G": 12, "H": 11, "I": 11, "J": 11, "K": 11,
                              "L": 11, "M": 11, "N": 11, "O": 11, "P": 12, "Q": 2})
        cards = [
            ("清洗前", meta["before"], C["text"]),
            ("清洗后", meta["after"], C["green"]),
            ("删除行", meta["before"] - meta["after"], C["red"]),
            ("重复行", meta["duplicates"], C["warn"]),
        ]
        for i, (label, value, color) in enumerate(cards):
            c1 = 2 + i * 3
            cl = ws_clean.Cells(8, c1)
            cv = ws_clean.Cells(9, c1)
            card = ws_clean.Range(ws_clean.Cells(8, c1), ws_clean.Cells(9, c1 + 2))
            fill(card, C["card"])
            border(card)
            label_rng = ws_clean.Range(ws_clean.Cells(8, c1), ws_clean.Cells(8, c1 + 2))
            value_rng = ws_clean.Range(ws_clean.Cells(9, c1), ws_clean.Cells(9, c1 + 2))
            label_rng.Merge()
            value_rng.Merge()
            label_rng.Value = label
            value_rng.Value = value
            font(label_rng, 8, False, C["muted"])
            align(label_rng, XL_CENTER, XL_MIDDLE, False)
            font(value_rng, 17, True, color)
            align(value_rng, XL_CENTER, XL_MIDDLE, False)
            ws_clean.Rows(8).RowHeight = 18
            ws_clean.Rows(9).RowHeight = 38
        merge(ws_clean, "B12:M12", "自动清洗规则（保守策略，可在 Web 工作台逐项调整）", size=11, bold=True)
        rule_rows = [
            ["规范化表头", "去空格、去换行、空列名补全", "启用"],
            ["文本清理", "首尾空格、空白转缺失", "启用"],
            ["类型转换", "unit_price 去“元”后转数值；日期统一", "启用"],
            ["去重", "按整行完全重复删除", "启用"],
            ["缺失值", "不擅自插补，保留缺失供分析决策", "关闭"],
            ["异常值", "不自动缩尾，避免掩盖真实业务事件", "关闭"],
        ]
        band_row(ws_clean, 14, ["B:C", "D:J", "K:M"], ["步骤", "策略", "状态"], header=True)
        for i, row in enumerate(rule_rows, start=15):
            band_row(ws_clean, i, ["B:C", "D:J", "K:M"], row, height=21)
        log = pd.DataFrame(meta["log"])[["step", "detail", "rows_before", "rows_after"]]
        merge(ws_clean, "B22:M22", "清洗日志（自动记录每一步的影响）", size=11, bold=True)
        band_row(ws_clean, 23, ["B:C", "D:K", "L:M", "N:O"],
                 ["步骤", "处理详情", "行数前", "行数后"], header=True)
        for i, row in enumerate(log.itertuples(index=False, name=None), start=24):
            band_row(ws_clean, i, ["B:C", "D:K", "L:M", "N:O"],
                     [str(row[0]), str(row[1]), str(row[2]), str(row[3])], height=21)
        merge(ws_clean, "B30:M30", "清洗结果预览（前 10 行）", size=11, bold=True)
        prev = clean_preview.head(10)
        write_table(ws_clean, prev, 32, 2, name="tblCleanPreview")

        # ------------------------------------------------------------ 模型（后面补）
        ws_model = new_sheet(wb, app, "数据模型", C["accent"])
        header_band(ws_model, "03 / MODEL", "数据模型",
                    "Power Query 三表入模 · 关系 · DAX 度量 · 模型透视")
        merge(ws_model, "B7:H7", "正在构建 Power Query 与数据模型…", size=11, color=C["muted"])

        ws_pivot = new_sheet(wb, app, "透视看板", C["accent"])
        header_band(ws_pivot, "04 / PIVOT", "透视看板",
                    "OLAP 模型透视 · 区域 × 渠道 · 销售额与毛利率")
        merge(ws_pivot, "B7:H7", "正在构建模型透视…", size=11, color=C["muted"])

        # ------------------------------------------------------------ 统计分析
        ws_stats = new_sheet(wb, app, "统计分析", C["accent"])
        header_band(ws_stats, "05 / STATS", "统计分析",
                    "原生公式速览 + 21 个方法的 Web 分析入口")
        set_widths(ws_stats, {"A": 2, "B": 22, "C": 22, "D": 4, "E": 48,
                              "F": 30, "G": 18, "H": 18})
        merge(ws_stats, "B8:H8", "描述统计（基于 tblSales 动态计算）", size=11, bold=True)
        stat_rows = [
            ("样本量 N", "=COUNTA(tblSales[order_id])", ""),
            ("销售额合计", "=SUM(tblSales[revenue])", "¥#,##0"),
            ("销售额均值", "=AVERAGE(tblSales[revenue])", "¥#,##0.00"),
            ("销售额中位数", "=MEDIAN(tblSales[revenue])", "¥#,##0.00"),
            ("销售额标准差", "=STDEV.S(tblSales[revenue])", "¥#,##0.00"),
            ("销售额最小值", "=MIN(tblSales[revenue])", "¥#,##0"),
            ("销售额最大值", "=MAX(tblSales[revenue])", "¥#,##0"),
            ("销量均值", "=AVERAGE(tblSales[qty])", "0.00"),
            ("折扣率均值", "=AVERAGE(tblSales[discount])", "0.0%"),
            ("客单价", "=IFERROR(SUM(tblSales[revenue])/COUNTA(tblSales[order_id]),0)", "¥#,##0.00"),
        ]
        for i, (label, formula, fmt) in enumerate(stat_rows, start=9):
            ws_stats.Cells(i, 2).Value = label
            ws_stats.Cells(i, 3).Value = formula
            if fmt:
                ws_stats.Cells(i, 3).NumberFormat = fmt
            font(ws_stats.Cells(i, 2), 9.5, False, C["muted"])
            font(ws_stats.Cells(i, 3), 9.5, True, C["text"])
            border(ws_stats.Range(ws_stats.Cells(i, 2), ws_stats.Cells(i, 3)), "#E6ECF5")
            ws_stats.Rows(i).RowHeight = 19
        merge(ws_stats, "B21:H21", "相关与一元回归（销售额 ~ 销量）", size=11, bold=True)
        rel_rows = [
            ("销量 ↔ 销售额", "=CORREL(tblSales[qty],tblSales[revenue])", "0.000"),
            ("折扣 ↔ 销售额", "=CORREL(tblSales[discount],tblSales[revenue])", "0.000"),
            ("回归斜率", "=SLOPE(tblSales[revenue],tblSales[qty])", "0.00"),
            ("回归截距", "=INTERCEPT(tblSales[revenue],tblSales[qty])", "¥#,##0.00"),
            ("R²", "=RSQ(tblSales[revenue],tblSales[qty])", "0.000"),
        ]
        for i, (label, formula, fmt) in enumerate(rel_rows, start=22):
            ws_stats.Cells(i, 2).Value = label
            ws_stats.Cells(i, 3).Value = formula
            ws_stats.Cells(i, 3).NumberFormat = fmt
            font(ws_stats.Cells(i, 2), 9.5, False, C["muted"])
            font(ws_stats.Cells(i, 3), 9.5, True, C["text"])
            border(ws_stats.Range(ws_stats.Cells(i, 2), ws_stats.Cells(i, 3)), "#E6ECF5")
            ws_stats.Rows(i).RowHeight = 19
        merge(ws_stats, "B28:H28", "完整方法库（Web 工作台，21 个方法 / 8 组）", size=11, bold=True)
        method_map = [
            ["描述统计", "样本量、均值、中位数、标准差、分位数", "descriptive"],
            ["正态性 / 方差齐性", "Shapiro-Wilk、Levene / Bartlett", "normality / variance"],
            ["t 检验", "单样本、双样本、配对", "t_one / t_two / t_paired"],
            ["方差分析", "单因素 ANOVA + 事后比较", "anova"],
            ["非参数检验", "Mann-Whitney、Wilcoxon、Kruskal-Wallis", "mann_whitney / wilcoxon / kruskal"],
            ["卡方 / Fisher", "列联表独立性、小样本精确检验", "chi_square / fisher"],
            ["相关与回归", "Pearson/Spearman、OLS、Logistic", "correlation / regression / logistic"],
            ["降维与聚类", "PCA、K-Means", "pca / kmeans"],
            ["时间序列", "移动平均、趋势、季节项", "timeseries"],
            ["生存分析", "Kaplan-Meier、Log-rank", "survival"],
            ["A/B 与样本量", "比例检验、功效/样本量估算", "ab_test / sample_size"],
        ]
        band_row(ws_stats, 29, ["B:C", "E", "F"], ["方法组", "覆盖内容", "方法 ID"], header=True)
        for i, row in enumerate(method_map, start=30):
            band_row(ws_stats, i, ["B:C", "E", "F"], row, height=19)
        merge(ws_stats, "B42:H43",
              "在 Web 工作台导入数据后，统计页会自动生成参数表单；所有结果可一键进入 Excel 报告。",
              size=9, color=C["muted"], bg=C["soft"])

        # ------------------------------------------------------------ 优化模拟
        ws_opt = new_sheet(wb, app, "优化模拟", C["accent2"])
        header_band(ws_opt, "06 / OPTIMIZE", "优化模拟",
                    "线性规划（Solver）+ 蒙特卡洛利润分布")
        set_widths(ws_opt, {"A": 2, "B": 20, "C": 14, "D": 14, "E": 14,
                            "F": 3, "G": 14, "H": 16, "I": 2})
        merge(ws_opt, "B8:H8", "1. 生产组合：在人工、原料、需求上限下最大化利润", size=11, bold=True)
        headers = ["", "产品A", "产品B", "产品C"]
        for j, h in enumerate(headers):
            cell = ws_opt.Cells(10, 2 + j)
            cell.Value = h
            fill(cell, C["navy2"])
            font(cell, 9.5, True, "#FFFFFF")
            align(cell, XL_CENTER, XL_MIDDLE, False)
            border(cell, C["navy2"])
        labels = ["单位利润", "单位人工", "单位原料", "需求上限", "决策产量"]
        values = [
            [p["profit"] for p in prod["products"]],
            [p["labor"] for p in prod["products"]],
            [p["material"] for p in prod["products"]],
            [p["demand"] for p in prod["products"]],
            [0, 0, 0],
        ]
        for i, (label, vals) in enumerate(zip(labels, values), start=11):
            ws_opt.Cells(i, 2).Value = label
            font(ws_opt.Cells(i, 2), 9.5, False, C["muted"])
            border(ws_opt.Range(ws_opt.Cells(i, 2), ws_opt.Cells(i, 5)), "#E6ECF5")
            for j, v in enumerate(vals):
                ws_opt.Cells(i, 3 + j).Value = v
                font(ws_opt.Cells(i, 3 + j), 10, i == 15, C["text"])
                align(ws_opt.Cells(i, 3 + j), XL_CENTER, XL_MIDDLE, False)
        # objective row: label and value each get a merged area
        merge(ws_opt, "B17:C17", "目标：总利润", size=10, bold=True,
              color=C["text"], bg=C["soft"])
        merge(ws_opt, "D17:E17", "", size=14, bold=True, color=C["green"], bg=C["soft"])
        ws_opt.Range("D17").Formula = "=SUMPRODUCT(C15:E15,C11:E11)"
        ws_opt.Range("D17").NumberFormat = "¥#,##0"
        align(ws_opt.Range("D17"), XL_CENTER, XL_MIDDLE, False)
        text_box(ws_opt, 30, 560, 180, 36, "用 Solver 求解", bg=C["accent2"], fg="#FFFFFF",
                 size=10, bold=True, line=None, macro="SolveProduction", align_h=XL_CENTER)
        merge(ws_opt, "B19:H20",
              "求解后产量自动写入 C15:E15；Solver 未启用时填入预计算示例解（A16 / B28 / C40），正式求解请启用 Solver 或使用 Web 工作台。",
              size=9, color=C["muted"], bg=C["soft"])
        # constraints
        for row, label, used_formula, limit in (
            (22, "人工使用", "=SUMPRODUCT(C15:E15,C12:E12)", prod["labor_available"]),
            (23, "原料使用", "=SUMPRODUCT(C15:E15,C13:E13)", prod["material_available"]),
        ):
            ws_opt.Cells(row, 2).Value = label
            ws_opt.Cells(row, 3).Formula = used_formula
            ws_opt.Cells(row, 4).Value = "上限"
            ws_opt.Cells(row, 5).Value = limit
            font(ws_opt.Cells(row, 2), 9.5, False, C["muted"])
            font(ws_opt.Cells(row, 4), 9.5, False, C["muted"])
            for col in (3, 5):
                border(ws_opt.Cells(row, col))
                font(ws_opt.Cells(row, col), 9.5, True, C["text"])
                align(ws_opt.Cells(row, col), XL_CENTER, XL_MIDDLE, False)
        merge(ws_opt, "B26:H26", "2. 蒙特卡洛：需求与单位成本不确定时的利润分布（按 F9 重算）", size=11, bold=True)
        mc_headers = ["模拟", "需求", "单位成本", "利润"]
        for j, h in enumerate(mc_headers):
            cell = ws_opt.Cells(28, 2 + j)
            cell.Value = h
            fill(cell, C["navy2"])
            font(cell, 9, True, "#FFFFFF")
            align(cell, XL_CENTER, XL_MIDDLE, False)
        for i in range(100):
            r = 29 + i
            ws_opt.Cells(r, 2).Value = i + 1
            ws_opt.Cells(r, 3).Formula = "=NORM.INV(RAND(),1000,150)"
            ws_opt.Cells(r, 4).Formula = "=NORM.INV(RAND(),55,6)"
            ws_opt.Cells(r, 5).Formula = "=(120-D%d)*C%d-8000" % (r, r)
            ws_opt.Cells(r, 3).NumberFormat = "#,##0"
            ws_opt.Cells(r, 4).NumberFormat = "0.00"
            ws_opt.Cells(r, 5).NumberFormat = "¥#,##0"
            if i % 2:
                ws_opt.Range(ws_opt.Cells(r, 2), ws_opt.Cells(r, 5)).Interior.Color = rgb(C["soft"])
        merge(ws_opt, "G28:H28", "模拟汇总", size=10, bold=True,
              color="#FFFFFF", bg=C["navy2"])
        summary = [
            ("均值利润", "=AVERAGE(E29:E128)", "¥#,##0"),
            ("5% 分位 (VaR)", "=PERCENTILE.INC(E29:E128,0.05)", "¥#,##0"),
            ("亏损概率", "=COUNTIF(E29:E128,\"<0\")/COUNT(E29:E128)", "0.0%"),
            ("95% 分位", "=PERCENTILE.INC(E29:E128,0.95)", "¥#,##0"),
        ]
        for i, (label, formula, fmt) in enumerate(summary, start=29):
            ws_opt.Cells(i, 7).Value = label
            ws_opt.Cells(i, 8).Value = formula
            ws_opt.Cells(i, 8).NumberFormat = fmt
            font(ws_opt.Cells(i, 7), 9, False, C["muted"])
            font(ws_opt.Cells(i, 8), 10, True, C["text"])
            border(ws_opt.Range(ws_opt.Cells(i, 7), ws_opt.Cells(i, 8)), "#E6ECF5")
            align(ws_opt.Cells(i, 8), XL_RIGHT, XL_MIDDLE, False)

        # ------------------------------------------------------------ 可视化
        ws_vis = new_sheet(wb, app, "可视化", C["accent"])
        header_band(ws_vis, "07 / VISUAL", "可视化", "区域、月度与渠道三张原生图表 · 改数据即更新")
        add_chart(ws_vis, ws_vis, "B8:C12", 30, 90, 360, 250, 51, "区域销售额", C["accent"])
        add_chart(ws_vis, ws_vis, "B8:C12", 410, 90, 360, 250, 4, "区域销售趋势", C["accent2"])
        add_chart(ws_vis, ws_vis, "B8:C12", 790, 90, 300, 250, -4120, "渠道结构", C["warn"])
        # placeholder data; replaced by chart data sheet below

        # ------------------------------------------------------------ 说明
        ws_help = new_sheet(wb, app, "使用说明", C["muted"])
        header_band(ws_help, "08 / GUIDE", "使用说明", "刷新、扩展、排错与交付边界")
        guide = [
            ("快速开始", "1. 在“销售明细”确认数据；2. 点“刷新全部数据”；3. 打开“透视看板”看区域×渠道；4. 统计/优化页查看方法示例；5. 用 Web 工作台处理任意 CSV/XLSX。"),
            ("数据源", "本工作簿的 Power Query 指向同目录 data/sales.csv、region.csv、product.csv。移动工作簿时请一起移动 data/，或运行 builder/build_template.py 重建。"),
            ("刷新", "“刷新全部数据”会执行 ThisWorkbook.RefreshAll，并刷新所有透视表；异步查询完成后再提示。"),
            ("模型", "三张表：销售事实、区域维表、产品维表；关系为多对一；DAX 度量使用 ASCII 名称，透视中显示中文标题。"),
            ("统计", "原生页提供描述统计、相关、一元回归公式；21 个方法（t/ANOVA/非参数/卡方/回归/PCA/聚类/生存/A-B）在 Web 工作台。"),
            ("优化", "原生页预置生产 LP 与 100 次蒙特卡洛；Solver 未启用时用 Web 工作台（SciPy）求解。"),
            ("排错", "若透视无数据：先刷新全部；若查询报路径错误：检查 data/ 是否存在；若按钮无效：启用宏（.xlsm）。"),
            ("边界", "仅保证 Microsoft Excel 365；WPS/Excel 2016 不保证模型透视与 VBA 行为。"),
        ]
        for i, (title, body) in enumerate(guide, start=8):
            merge(ws_help, f"B{i}:D{i}", title, size=10, bold=True, color=C["accent"])
            merge(ws_help, f"E{i}:N{i}", body, size=9, color=C["text"])
            ws_help.Rows(i).RowHeight = 44
            border(ws_help.Range(f"B{i}:N{i}"), "#E6ECF5")
        merge(ws_help, "B19:N19", "Web 工作台：http://127.0.0.1:5000  ·  启动：python app/server.py",
              size=10, bold=True, color="#FFFFFF", bg=C["navy"])
        text_box(ws_help, 760, 480, 190, 34, "打开 Web 工作台", bg=C["accent"], fg="#FFFFFF",
                 size=9, bold=True, line=None, macro="OpenWebWorkbench", align_h=XL_CENTER)

        # ------------------------------------------------------------ 图表数据
        ws_chart = new_sheet(wb, app, "图表数据", C["muted"])
        header_band(ws_chart, "DATA", "图表数据", "原生图表的静态汇总源；替换数据后图表自动更新")
        merge(ws_chart, "B7:C7", "区域", size=9, bold=True)
        ws_chart.Range("B8").Value = "区域"
        ws_chart.Range("C8").Value = "销售额"
        for i, row in chart_region.iterrows():
            ws_chart.Cells(9 + i, 2).Value = row["region"]
            ws_chart.Cells(9 + i, 3).Value = row["revenue"]
            ws_chart.Cells(9 + i, 3).NumberFormat = "¥#,##0"
        merge(ws_chart, "E7:F7", "月份", size=9, bold=True)
        ws_chart.Range("E8").Value = "月份"
        ws_chart.Range("F8").Value = "销售额"
        for i, row in chart_month.iterrows():
            try:
                month_label = pd.to_datetime(str(row["month"])).strftime("%m月")
            except Exception:
                month_label = str(row["month"])
            ws_chart.Cells(9 + i, 5).Value = month_label
            ws_chart.Cells(9 + i, 6).Value = row["revenue"]
            ws_chart.Cells(9 + i, 6).NumberFormat = "¥#,##0"
        merge(ws_chart, "H7:I7", "渠道", size=9, bold=True)
        ws_chart.Range("H8").Value = "渠道"
        ws_chart.Range("I8").Value = "销售额"
        for i, row in chart_channel.iterrows():
            ws_chart.Cells(9 + i, 8).Value = row["channel"]
            ws_chart.Cells(9 + i, 9).Value = row["revenue"]
            ws_chart.Cells(9 + i, 9).NumberFormat = "¥#,##0"

        # replace placeholder charts with real sources
        for shp in list(ws_vis.Shapes):
            if shp.Type == 3:  # chart
                shp.Delete()
        add_chart(ws_vis, ws_chart, "B8:C12", 30, 90, 380, 250, 51, "区域销售额", C["accent"])
        ch_month = add_chart(ws_vis, ws_chart, "E8:F14", 430, 90, 380, 250, 4,
                             "月度销售额", C["accent2"])
        # Build the monthly series explicitly: avoids Excel treating the month
        # column as a second series and showing an extra zero line.
        while ch_month.SeriesCollection().Count:
            ch_month.SeriesCollection(1).Delete()
        ch_month.SeriesCollection().NewSeries()
        s_month = ch_month.SeriesCollection(1)
        s_month.Name = "销售额"
        s_month.Values = ws_chart.Range("F9:F14")
        s_month.XValues = ws_chart.Range("E9:E14")
        s_month.Format.Line.ForeColor.RGB = rgb(C["accent2"])
        s_month.Format.Line.Weight = 2.25
        ch_month.Axes(1).TickLabels.Font.Size = 8
        ch_month.Axes(2).TickLabels.Font.Size = 8
        ch_month.Axes(2).HasMajorGridlines = MSO_TRUE
        add_chart(ws_vis, ws_chart, "H8:I11", 30, 370, 300, 230, -4120, "渠道结构", C["warn"], legend=True)
        # insight card
        top_region = chart_region.sort_values("revenue", ascending=False).head(2)
        share = top_region["revenue"].sum() / chart_region["revenue"].sum()
        peak = chart_month.loc[chart_month["revenue"].idxmax()]
        channel_total = chart_channel["revenue"].sum()
        channel_bits = " / ".join(
            f"{row['channel']} {row['revenue']/channel_total*100:.0f}%"
            for _, row in chart_channel.iterrows()
        )
        text_box(ws_vis, 380, 380, 380, 170,
                 "READOUT\n\n区域集中度  华东 + 西南贡献 "
                 + f"{share*100:.1f}%\n月度峰值  {str(peak['month'])[-2:]} 月  ¥{peak['revenue']:,.0f}"
                 + "\n渠道结构  " + channel_bits,
                 bg=C["navy"], fg="#DCE8FF", size=10, bold=False, line=None)
        merge(ws_vis, "B44:N45",
              "图表主题：深蓝 / 青绿 / 琥珀；修改“图表数据”中的数值或替换数据源，图表会自动更新。",
              size=9, color=C["muted"], bg=C["soft"])

        # ------------------------------------------------------------ 设置
        ws_set = new_sheet(wb, app, "设置", C["muted"])
        ws_set.Range("B2").Value = "DataForge 原生模板"
        ws_set.Range("B3").Value = "版本"
        ws_set.Range("C3").Value = "1.0"
        ws_set.Range("B4").Value = "构建时间"
        ws_set.Range("C4").Value = datetime.now().strftime("%Y-%m-%d %H:%M")
        ws_set.Range("B5").Value = "数据目录"
        ws_set.Range("C5").Value = str(DATA)
        ws_set.Range("B6").Value = "Web 工作台"
        ws_set.Range("C6").Value = "http://127.0.0.1:5000"
        ws_set.Range("B7").Value = "主题"
        ws_set.Range("C7").Value = "ocean / navy + blue + teal"
        for i in range(2, 8):
            font(ws_set.Cells(i, 2), 9, True, C["muted"])
            font(ws_set.Cells(i, 3), 9, False, C["text"])
        ws_set.Visible = XL_HIDDEN
        ws_chart.Visible = XL_HIDDEN

        # ------------------------------------------------------------ Power Query
        print("building queries/model...", flush=True)
        queries = [
            ("qSales", "sales.csv", '{{"order_date", type date}, {"qty", Int64.Type}, {"unit_price", type number}, {"discount", type number}, {"revenue", type number}, {"cost", type number}}'),
            ("qRegion", "region.csv", "{}"),
            ("qProduct", "product.csv", "{}"),
        ]
        for qname, fname, types in queries:
            path = str(DATA / fname).replace("\\", "\\\\")
            m = (
                'let Source = Csv.Document(File.Contents("' + path + '"),[Delimiter=",", Encoding=65001]), '
                'Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true])'
            )
            if types != "{}":
                m += ", Typed = Table.TransformColumnTypes(Promoted," + types + ") in Typed"
            else:
                m += " in Promoted"
            wb.Queries.Add(qname, m, "")
            cs = ("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location="
                  + qname + ';Extended Properties=""')
            conn = wb.Connections.Add2(qname, qname, cs, ["SELECT * FROM [" + qname + "]"], 2, True, False)
            conn.OLEDBConnection.BackgroundQuery = False
            conn.Refresh()
            print("  query", qname, "ok", flush=True)

        model = wb.Model
        model.Initialize()
        byconn = {}
        for i in range(1, model.ModelTables.Count + 1):
            t = model.ModelTables(i)
            byconn[t.SourceWorkbookConnection.Name] = t
        s, r, p = byconn["qSales"], byconn["qRegion"], byconn["qProduct"]
        model.ModelRelationships.Add(s.ModelTableColumns("region_id"), r.ModelTableColumns("region_id"))
        model.ModelRelationships.Add(s.ModelTableColumns("product_id"), p.ModelTableColumns("product_id"))

        money = model.ModelFormatCurrency
        money.Symbol = "¥"
        money.DecimalPlaces = 0
        pct = model.ModelFormatPercentageNumber
        pct.DecimalPlaces = 1
        model.ModelMeasures.Add("TotalSales", s, "SUM('" + s.Name + "'[revenue])", money)
        model.ModelMeasures.Add("TotalCost", s, "SUM('" + s.Name + "'[cost])", money)
        model.ModelMeasures.Add("GrossProfit", s, "[TotalSales]-[TotalCost]", money)
        model.ModelMeasures.Add("GrossMargin", s, "DIVIDE([GrossProfit],[TotalSales])", pct)
        model.ModelMeasures.Add("OrderCount", s, "COUNTROWS('" + s.Name + "')", model.ModelFormatWholeNumber)
        print("  model tables", model.ModelTables.Count, "rels", model.ModelRelationships.Count,
              "measures", model.ModelMeasures.Count, flush=True)

        # ------------------------------------------------------------ 数据模型页
        ws_model.Range("B7:H40").ClearContents()
        set_widths(ws_model, {"A": 2, "B": 18, "C": 14, "D": 10, "E": 24,
                              "F": 12, "G": 12, "H": 12, "I": 2})
        merge(ws_model, "B7:H7", "表与关系", size=11, bold=True)
        mt_rows = [
            ["销售事实", s.Name, f"{len(sales):,}", "多端 · 订单粒度", "qSales"],
            ["区域维表", r.Name, f"{len(region_dim)}", "一端 · region_id", "qRegion"],
            ["产品维表", p.Name, f"{len(product_dim)}", "一端 · product_id", "qProduct"],
        ]
        band_row(ws_model, 9, ["B:C", "D", "E", "F:G", "H"],
                 ["逻辑名", "模型表名", "行数", "角色", "查询"], header=True)
        for i, row in enumerate(mt_rows, start=10):
            band_row(ws_model, i, ["B:C", "D", "E", "F:G", "H"], row, height=22)
        merge(ws_model, "B15:H15", "关系（多对一）", size=11, bold=True)
        band_row(ws_model, 16, ["B:C", "D", "E:F", "G:H"],
                 ["外键（多端）", "→", "主键（一端）", "基数"], header=True)
        band_row(ws_model, 17, ["B:C", "D", "E:F", "G:H"],
                 ["销售事实[region_id]", "→", "区域维表[region_id]", "多对一"])
        band_row(ws_model, 18, ["B:C", "D", "E:F", "G:H"],
                 ["销售事实[product_id]", "→", "产品维表[product_id]", "多对一"])
        merge(ws_model, "B21:H21", "DAX 度量（ASCII 名称，透视中显示中文）", size=11, bold=True)
        band_row(ws_model, 22, ["B", "C:E", "F:G", "H"],
                 ["度量名", "公式", "显示名", "格式"], header=True)
        measures = [
            ["TotalSales", "SUM(revenue)", "总销售额", "¥#,##0"],
            ["TotalCost", "SUM(cost)", "总成本", "¥#,##0"],
            ["GrossProfit", "[TotalSales]-[TotalCost]", "毛利", "¥#,##0"],
            ["GrossMargin", "DIVIDE([GrossProfit],[TotalSales])", "毛利率", "0.0%"],
            ["OrderCount", "COUNTROWS(sales)", "订单数", "#,##0"],
        ]
        for i, row in enumerate(measures, start=23):
            band_row(ws_model, i, ["B", "C:E", "F:G", "H"], row, height=21)
        # diagram
        text_box(ws_model, 700, 210, 240, 80, "销售事实\nqSales · 360 行", bg=C["soft"], fg=C["accent"],
                 size=10, bold=True, line=C["accent"])
        text_box(ws_model, 700, 330, 115, 64, "区域维表\n4 行", bg=C["soft2"], fg=C["accent2"],
                 size=9, bold=True, line=C["accent2"])
        text_box(ws_model, 825, 330, 115, 64, "产品维表\n9 行", bg=C["soft2"], fg=C["accent2"],
                 size=9, bold=True, line=C["accent2"])
        for x in (757, 882):
            line = ws_model.Shapes.AddLine(x, 290, x, 330)
            line.Line.ForeColor.RGB = rgb(C["muted"])
            line.Line.Weight = 1.2
        merge(ws_model, "B31:H32",
              "模型表名由 Excel 自动生成（查询 / 查询 1 / 查询 2），关系与度量已持久化；刷新后保持不变。",
              size=9, color=C["muted"], bg=C["soft"])

        # ------------------------------------------------------------ 模型透视
        print("building pivot...", flush=True)
        ws_pivot.Range("B7:H50").ClearContents()
        set_widths(ws_pivot, {"A": 2, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14,
                              "G": 14, "H": 14, "I": 14, "J": 14, "K": 14,
                              "L": 14, "M": 14, "N": 2})
        # KPI cards: label row + value row
        kpis = [
            ("总销售额", "=SUM(tblSales[revenue])", "¥#,##0"),
            ("毛利", "=SUM(tblSales[revenue])-SUM(tblSales[cost])", "¥#,##0"),
            ("毛利率", "=IFERROR((SUM(tblSales[revenue])-SUM(tblSales[cost]))/SUM(tblSales[revenue]),0)", "0.0%"),
            ("订单数", "=COUNTA(tblSales[order_id])", "#,##0"),
        ]
        for i, (label, formula, fmt) in enumerate(kpis):
            c1 = 2 + i * 3
            card = ws_pivot.Range(ws_pivot.Cells(8, c1), ws_pivot.Cells(9, c1 + 2))
            fill(card, C["card"])
            border(card)
            lab = ws_pivot.Range(ws_pivot.Cells(8, c1), ws_pivot.Cells(8, c1 + 2))
            val = ws_pivot.Range(ws_pivot.Cells(9, c1), ws_pivot.Cells(9, c1 + 2))
            lab.Merge()
            val.Merge()
            lab.Value = label
            val.Value = formula
            font(lab, 8, False, C["muted"])
            align(lab, XL_LEFT, XL_BOTTOM, False)
            lab.IndentLevel = 1
            font(val, 16, True, C["text"])
            val.NumberFormat = fmt
            align(val, XL_LEFT, XL_TOP, False)
            val.IndentLevel = 1
            ws_pivot.Rows(8).RowHeight = 18
            ws_pivot.Rows(9).RowHeight = 28
        pc = wb.PivotCaches().Create(2, model.DataModelConnection, 5)
        pt = pc.CreatePivotTable("透视看板!R11C2", "ptModel", 5)
        cf_region = pt.CubeFields("[" + r.Name + "].[region_name]")
        cf_channel = pt.CubeFields("[" + s.Name + "].[channel]")
        try:
            cf_region.Caption = "区域"
            cf_channel.Caption = "渠道"
            pt.DataPivotField.Caption = "指标"
        except Exception as exc:
            print("caption skipped", exc, flush=True)
        cf_region.Orientation = 1
        cf_channel.Orientation = 2
        pt.AddDataField(pt.CubeFields("[Measures].[TotalSales]"), "总销售额")
        pt.AddDataField(pt.CubeFields("[Measures].[GrossMargin]"), "毛利率")
        pt.RowAxisLayout(1)
        pt.TableStyle2 = "PivotStyleMedium2"
        pt.RowGrand = True
        pt.ColumnGrand = True
        pt.DisplayFieldCaptions = False
        pt.RefreshTable()
        try:
            pt.DataFields(1).NumberFormat = "¥#,##0"
            pt.DataFields(2).NumberFormat = "0.0%"
        except Exception:
            pass
        print("  pivot cube", pt.CubeFields.Count, "datafields", pt.DataFields.Count,
              "range", pt.TableRange2.Address, flush=True)
        # slicers
        try:
            sc_region = wb.SlicerCaches.Add2(pt, "[" + r.Name + "].[region_name]", "区域切片")
            sc_region.Slicers.Add(ws_pivot, 1, "区域", "区域", 330, 30, 150, 120)
            sc_channel = wb.SlicerCaches.Add2(pt, "[" + s.Name + "].[channel]", "渠道切片")
            sc_channel.Slicers.Add(ws_pivot, 1, "渠道", "渠道", 330, 200, 150, 120)
            try:
                sc_product = wb.SlicerCaches.Add2(pt, "[" + p.Name + "].[category]", "品类切片")
                sc_product.Slicers.Add(ws_pivot, 1, "品类", "品类", 330, 370, 150, 120)
            except Exception as exc:
                print("  product slicer skipped", exc, flush=True)
            for cache in (sc_region, sc_channel):
                try:
                    cache.Slicers(1).Style = "SlicerStyleLight1"
                except Exception:
                    pass
            try:
                sc_product.Slicers(1).Style = "SlicerStyleLight1"
            except Exception:
                pass
            print("  slicers", wb.SlicerCaches.Count, flush=True)
        except Exception as exc:
            print("  slicer skipped", exc, flush=True)
        # native charts
        add_chart(ws_pivot, ws_chart, "B8:C12", 760, 100, 300, 210, 51, "区域销售额", C["accent"])
        add_chart(ws_pivot, ws_chart, "H8:I11", 760, 380, 300, 190, -4120, "渠道结构", C["warn"], legend=True)
        merge(ws_pivot, "B46:M47",
              "透视口径：行=区域，列=渠道，值=总销售额/毛利率；切片器可联动筛选。切换“数据模型”页可查看关系与度量。",
              size=9, color=C["muted"], bg=C["soft"])

        # ------------------------------------------------------------ VBA
        print("adding VBA...", flush=True)
        vba = r'''
Option Explicit

Public Sub GoSheet(ByVal sheetName As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(sheetName).Activate
    If Err.Number <> 0 Then
        MsgBox "未找到工作表：" & sheetName, vbExclamation
    End If
    On Error GoTo 0
End Sub

Public Sub GoHome()
    GoSheet "首页"
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

Public Sub GoSales()
    GoSheet "销售明细"
End Sub

Public Sub GoClean()
    GoSheet "清洗演示"
End Sub

Public Sub GoModel()
    GoSheet "数据模型"
End Sub

Public Sub GoPivot()
    GoSheet "透视看板"
End Sub

Public Sub GoStats()
    GoSheet "统计分析"
End Sub

Public Sub GoOptimize()
    GoSheet "优化模拟"
End Sub

Public Sub GoVisual()
    GoSheet "可视化"
End Sub

Public Sub GoHelp()
    GoSheet "使用说明"
End Sub

Public Sub ChooseDataFolder()
    Dim dlg As FileDialog
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    dlg.Title = "选择包含 sales.csv / region.csv / product.csv 的 data 文件夹"
    dlg.AllowMultiSelect = False
    On Error Resume Next
    dlg.InitialFileName = ThisWorkbook.Worksheets("设置").Range("C5").Value
    On Error GoTo 0
    If dlg.Show = -1 Then ApplyDataFolder dlg.SelectedItems(1), False
End Sub

Public Sub ApplyDataFolder(ByVal newRoot As String, Optional ByVal silent As Boolean = False)
    Dim wsSet As Worksheet, q As WorkbookQuery
    Dim oldRoot As String, oldEsc As String, newEsc As String, f As String, missing As String
    On Error GoTo fail
    newRoot = Trim(newRoot)
    If Right(newRoot, 1) = "\" Then newRoot = Left(newRoot, Len(newRoot) - 1)
    If Dir(newRoot & "\sales.csv") = "" Then missing = "sales.csv"
    If Dir(newRoot & "\region.csv") = "" Then missing = missing & " region.csv"
    If Dir(newRoot & "\product.csv") = "" Then missing = missing & " product.csv"
    If Len(missing) > 0 Then
        If Not silent Then MsgBox "所选文件夹缺少：" & missing, vbExclamation
        Exit Sub
    End If
    Set wsSet = ThisWorkbook.Worksheets("设置")
    oldRoot = wsSet.Range("C5").Value
    oldEsc = Replace(oldRoot, "\", "\\")
    newEsc = Replace(newRoot, "\", "\\")
    For Each q In ThisWorkbook.Queries
        f = q.Formula
        If InStr(1, f, oldEsc, vbTextCompare) > 0 Then
            q.Formula = Replace(f, oldEsc, newEsc, 1, -1, vbTextCompare)
        ElseIf InStr(1, f, oldRoot, vbTextCompare) > 0 Then
            q.Formula = Replace(f, oldRoot, newRoot, 1, -1, vbTextCompare)
        End If
    Next q
    wsSet.Range("C5").Value = newRoot
    Application.StatusBar = "正在刷新数据..."
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    Application.StatusBar = False
    If Not silent Then MsgBox "数据路径已更新，查询已刷新。", vbInformation
    Exit Sub
fail:
    Application.StatusBar = False
    If Not silent Then MsgBox "设置数据路径失败：" & Err.Description, vbExclamation
End Sub

Public Sub RefreshWorkbook()
    On Error GoTo fail
    Application.StatusBar = "正在刷新 Power Query 与透视表..."
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    Dim ws As Worksheet, pt As PivotTable
    For Each ws In ThisWorkbook.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws
    Application.StatusBar = False
    MsgBox "数据已刷新。", vbInformation
    Exit Sub
fail:
    Application.StatusBar = False
    MsgBox "刷新失败：" & Err.Description, vbExclamation
End Sub

Public Sub OpenWebWorkbench()
    On Error Resume Next
    ThisWorkbook.FollowHyperlink "http://127.0.0.1:5000"
    If Err.Number <> 0 Then
        MsgBox "请先在项目目录运行 python app/server.py，然后访问 http://127.0.0.1:5000", vbInformation
    End If
    On Error GoTo 0
End Sub

Public Sub FillDemoSolution()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("优化模拟")
    On Error Resume Next
    ws.Range("$C$15:$E$15").Value = Array(16, 28, 40)
    Application.Calculate
End Sub

Public Sub SolveProduction()
    Dim ws As Worksheet, ai As AddIn
    Set ws = ThisWorkbook.Worksheets("优化模拟")
    On Error Resume Next
    For Each ai In AddIns
        If InStr(1, ai.Name, "SOLVER", vbTextCompare) > 0 Then ai.Installed = True
    Next ai
    On Error GoTo noSolver
    ws.Activate
    Application.Run "Solver.xlam!SolverReset"
    Application.Run "Solver.xlam!SolverOk", ws.Range("$D$17"), 1, 0, ws.Range("$C$15:$E$15"), 1
    Application.Run "Solver.xlam!SolverAdd", ws.Range("$C$22"), 1, ws.Range("$E$22")
    Application.Run "Solver.xlam!SolverAdd", ws.Range("$C$23"), 1, ws.Range("$E$23")
    Application.Run "Solver.xlam!SolverAdd", ws.Range("$C$15:$E$15"), 1, ws.Range("$C$14:$E$14")
    Application.Run "Solver.xlam!SolverAdd", ws.Range("$C$15:$E$15"), 3, 0
    Application.Run "Solver.xlam!SolverSolve", True
    Application.Run "Solver.xlam!SolverFinish", 1
    MsgBox "求解完成：最大利润 " & Format(ws.Range("$D$17").Value, "¥#,##0"), vbInformation
    Exit Sub
noSolver:
    FillDemoSolution
    MsgBox "Solver 未启用或求解失败，已填入预计算示例最优解（A16 / B28 / C40），利润 " & Format(ws.Range("$D$17").Value, "¥#,##0") & "。正式求解请启用 Solver 或使用 Web 工作台。", vbExclamation
End Sub

Public Sub ShowShortcuts()
    MsgBox "快捷键：" & vbCrLf & _
           "F9 重算蒙特卡洛" & vbCrLf & _
           "Ctrl+Alt+F5 全部刷新" & vbCrLf & _
           "Alt+F11 打开 VBA 编辑器", vbInformation
End Sub
'''
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = "modWorkbench"
        comp.CodeModule.AddFromString(vba)
        this_wb = wb.VBProject.VBComponents("ThisWorkbook").CodeModule
        this_wb.AddFromString(
            'Private Sub Workbook_Open()\n'
            '    On Error Resume Next\n'
            '    ThisWorkbook.Worksheets("首页").Activate\n'
            '    ActiveWindow.ScrollRow = 1\n'
            '    ActiveWindow.ScrollColumn = 1\n'
            '    Application.DisplayGridlines = False\n'
            'End Sub\n'
        )
        for shp, macro in PENDING_ACTIONS:
            try:
                shp.OnAction = macro
            except Exception as exc:
                print("OnAction failed", macro, exc, flush=True)
        PENDING_ACTIONS.clear()

        # ------------------------------------------------------------ finish
        app.Calculation = -4105  # automatic
        print_areas = {
            "首页": "A1:P40",
            "销售明细": "A1:Q367",
            "区域维表": "A1:H20",
            "产品维表": "A1:H20",
            "清洗演示": "A1:P42",
            "数据模型": "A1:P35",
            "透视看板": "A1:S48",
            "统计分析": "A1:H40",
            "优化模拟": "A1:H36",
            "可视化": "A1:P43",
            "使用说明": "A1:N20",
        }
        for ws in wb.Worksheets:
            ws.Activate()
            try:
                app.ActiveWindow.DisplayGridlines = False
                app.ActiveWindow.Zoom = 90
            except Exception:
                pass
            ws.PageSetup.Orientation = XL_LANDSCAPE if ws.Name not in ("首页", "使用说明") else XL_PORTRAIT
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = 1 if ws.Name == "可视化" else False
            if ws.Name in print_areas:
                ws.PageSetup.PrintArea = print_areas[ws.Name]
        cover.Activate()
        app.ActiveWindow.ScrollRow = 1
        app.ActiveWindow.ScrollColumn = 1
        wb.SaveAs(str(TARGET), 52)  # xlOpenXMLWorkbookMacroEnabled
        print("saved", TARGET, flush=True)

        # reopen verification
        wb.Close(False)
        wb = app.Workbooks.Open(str(TARGET))
        model = wb.Model
        pt = wb.Worksheets("透视看板").PivotTables(1)
        print("reopen tables", model.ModelTables.Count, "rels", model.ModelRelationships.Count,
              "measures", model.ModelMeasures.Count, "datafields", pt.DataFields.Count,
              "vba", wb.VBProject.VBComponents.Count, flush=True)
        print("reopen pivot range", pt.TableRange2.Address, flush=True)
        print("reopen values", pt.TableRange2.Value, flush=True)
        print("OK", flush=True)
    finally:
        try:
            if wb:
                wb.Close(False)
        except Exception as exc:
            print("close failed", exc, flush=True)
        try:
            if app:
                app.Quit()
        except Exception as exc:
            print("quit failed", exc, flush=True)
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ACCESS_KEY, 0, winreg.KEY_SET_VALUE) as k:
                if had:
                    winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, int(old))
                else:
                    try:
                        winreg.DeleteValue(k, "AccessVBOM")
                    except FileNotFoundError:
                        pass
            print("AccessVBOM restored", had, old, flush=True)
        except Exception as exc:
            print("restore failed", exc, flush=True)


if __name__ == "__main__":
    build()
