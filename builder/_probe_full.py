import os
import tempfile
import winreg

import win32com.client as win32

root = os.path.join(tempfile.gettempdir(), "dsh_model_full")
path = os.path.join(root, "model_full.xlsm")
key = r"Software\Microsoft\Office\16.0\Excel\Security"

try:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_READ) as k:
        old, typ = winreg.QueryValueEx(k, "AccessVBOM")
        had = True
except FileNotFoundError:
    old, typ, had = None, None, False

with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_SET_VALUE) as k:
    winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, 1)

app = None
wb = None
try:
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    wb = app.Workbooks.Add()
    wb.Worksheets(1).Name = "Raw"
    for name, file in [("Sales", "sales"), ("Region", "region"), ("Product", "product")]:
        p = os.path.join(root, file + ".csv").replace("\\", "\\\\")
        typed = ''
        if file == "sales":
            typed = ', Typed = Table.TransformColumnTypes(Promoted,{{"qty", Int64.Type},{"revenue", type number},{"cost", type number}}) in Typed'
        else:
            typed = ' in Promoted'
        m = (
            'let Source = Csv.Document(File.Contents("'
            + p
            + '"),[Delimiter=",", Encoding=65001]), '
            'Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true])'
            + typed
        )
        wb.Queries.Add("q" + name, m, "")
        cs = (
            "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=q"
            + name
            + ';Extended Properties=""'
        )
        conn = wb.Connections.Add2(
            "q" + name, "q" + name, cs, ["SELECT * FROM [q" + name + "]"], 2, True, False
        )
        conn.OLEDBConnection.BackgroundQuery = False
        conn.Refresh()

    model = wb.Model
    model.Initialize()
    byconn = {}
    for i in range(1, model.ModelTables.Count + 1):
        t = model.ModelTables(i)
        byconn[t.SourceWorkbookConnection.Name] = t
    s = byconn["qSales"]
    r = byconn["qRegion"]
    p = byconn["qProduct"]
    model.ModelRelationships.Add(
        s.ModelTableColumns("region_id"), r.ModelTableColumns("region_id")
    )
    model.ModelRelationships.Add(
        s.ModelTableColumns("product_id"), p.ModelTableColumns("product_id")
    )

    fmt = model.ModelFormatCurrency
    fmt.Symbol = "¥"
    fmt.DecimalPlaces = 0
    model.ModelMeasures.Add("TotalSales", s, "SUM('" + s.Name + "'[revenue])", fmt)
    model.ModelMeasures.Add("TotalCost", s, "SUM('" + s.Name + "'[cost])", fmt)
    model.ModelMeasures.Add("GrossProfit", s, "[TotalSales]-[TotalCost]", fmt)
    pf = model.ModelFormatPercentageNumber
    pf.DecimalPlaces = 1
    model.ModelMeasures.Add("GrossMargin", s, "DIVIDE([GrossProfit],[TotalSales])", pf)
    model.ModelMeasures.Add(
        "OrderCount", s, "COUNTROWS('" + s.Name + "')", model.ModelFormatWholeNumber
    )
    print("measures", model.ModelMeasures.Count, flush=True)

    ws2 = wb.Worksheets.Add()
    ws2.Name = "ModelPivot"
    pc = wb.PivotCaches().Create(2, model.DataModelConnection, 5)
    pt = pc.CreatePivotTable("ModelPivot!R3C1", "ptModel", 5)
    pt.CubeFields("[" + r.Name + "].[region_name]").Orientation = 1
    pt.CubeFields("[" + s.Name + "].[channel]").Orientation = 2
    pt.AddDataField(pt.CubeFields("[Measures].[TotalSales]"), "总销售额")
    pt.AddDataField(pt.CubeFields("[Measures].[GrossMargin]"), "毛利率")
    pt.RowAxisLayout(1)
    pt.TableStyle2 = "PivotStyleMedium9"
    pt.RefreshTable()
    print("cube", pt.CubeFields.Count, "data", pt.DataFields.Count, flush=True)
    print("range", pt.TableRange2.Address, flush=True)
    print("values", pt.TableRange2.Value, flush=True)

    vbp = wb.VBProject
    comp = vbp.VBComponents.Add(1)
    comp.Name = "modProbe"
    comp.CodeModule.AddFromString('Public Sub Hello()\n    MsgBox "hello"\nEnd Sub\n')
    wb.SaveAs(path, 52)
    wb.Close(False)
    wb = None
    print("saved", path, flush=True)

    wb = app.Workbooks.Open(path)
    model = wb.Model
    print(
        "reopen tables",
        model.ModelTables.Count,
        "rels",
        model.ModelRelationships.Count,
        "measures",
        model.ModelMeasures.Count,
        flush=True,
    )
    pt = wb.Worksheets("ModelPivot").PivotTables(1)
    print("reopen cube", pt.CubeFields.Count, "data", pt.DataFields.Count, flush=True)
    print("reopen vba", wb.VBProject.VBComponents.Count, flush=True)
    print("reopen values", pt.TableRange2.Value, flush=True)
    print("OK", flush=True)
finally:
    try:
        if wb:
            wb.Close(False)
    except Exception as e:
        print("close fail", e, flush=True)
    try:
        if app:
            app.Quit()
    except Exception as e:
        print("quit fail", e, flush=True)
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_SET_VALUE
        ) as k:
            if had:
                winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, int(old))
            else:
                try:
                    winreg.DeleteValue(k, "AccessVBOM")
                except FileNotFoundError:
                    pass
        print("AccessVBOM restored", had, old, flush=True)
    except Exception as e:
        print("restore fail", e, flush=True)
