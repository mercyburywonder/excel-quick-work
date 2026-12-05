"""Open the generated workbook, report structure, export a PDF preview."""
from __future__ import annotations

import sys
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = ROOT.parent.parent
XLSM = ROOT / "app" / "static" / "template" / "Excel数据工作台.xlsm"
PDF = PROJECT_ROOT / "数据" / "运行数据" / "template_preview.pdf"
PDF.parent.mkdir(parents=True, exist_ok=True)


def main() -> None:
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    wb = app.Workbooks.Open(str(XLSM))
    try:
        print("sheets", wb.Worksheets.Count, [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)])
        print("queries", wb.Queries.Count, [wb.Queries(i).Name for i in range(1, wb.Queries.Count + 1)])
        print("connections", wb.Connections.Count)
        print("model tables", wb.Model.ModelTables.Count, "rels", wb.Model.ModelRelationships.Count,
              "measures", wb.Model.ModelMeasures.Count)
        for i in range(1, wb.Model.ModelMeasures.Count + 1):
            m = wb.Model.ModelMeasures(i)
            print("  measure", m.Name, m.Formula)
        pt = wb.Worksheets("透视看板").PivotTables(1)
        print("pivot", pt.Name, pt.TableRange2.Address, "datafields", pt.DataFields.Count)
        print("vba components", wb.VBProject.VBComponents.Count)
        cover = wb.Worksheets("首页")
        print("cover shapes", cover.Shapes.Count)
        for i in range(1, cover.Shapes.Count + 1):
            sh = cover.Shapes(i)
            if sh.OnAction:
                print("  action", sh.Name, sh.OnAction)
        for name in ("销售明细", "清洗演示", "数据模型", "透视看板", "统计分析", "优化模拟", "可视化", "使用说明"):
            ws = wb.Worksheets(name)
            print("sheet", name, "used", ws.UsedRange.Address, "shapes", ws.Shapes.Count,
                  "charts", ws.ChartObjects().Count)
        print("pivot chart objects", wb.Worksheets("透视看板").ChartObjects().Count)
        # make every visible sheet fit one page, then export all
        for i in range(1, wb.Worksheets.Count + 1):
            ws = wb.Worksheets(i)
            if ws.Visible != -1:
                ws.PageSetup.Zoom = False
                ws.PageSetup.FitToPagesWide = 1
                ws.PageSetup.FitToPagesTall = 1
                ws.PageSetup.Orientation = 2
        wb.ExportAsFixedFormat(0, str(PDF), 0, True, False)
        print("pdf", PDF, PDF.exists(), PDF.stat().st_size if PDF.exists() else 0)
    finally:
        wb.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
