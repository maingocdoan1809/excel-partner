/* Spike: which parts of the WPS Spreadsheets object model the Excel tools need actually work. Each probe runs on a scratch sheet and
 * reports one line to the bridge ("PROBE <name> OK|FAIL <detail>"), so the matrix can be read from the bridge log. */
(function () {
  var out = document.getElementById("out");
  var lines = [];
  var app = window.Application;
  function report(name, ok, detail) {
    var line = "PROBE " + name + " " + (ok ? "OK" : "FAIL") + " " + String(detail === undefined ? "" : detail).slice(0, 200);
    lines.push(line);
    out.textContent = lines.join("\n");
    try { fetch(location.origin + "/addin/wps-report", { method: "POST", body: line }); } catch (e) { /* shown on the page */ }
  }
  function show(v) { try { return typeof v === "object" ? JSON.stringify(v) : String(v); } catch (e) { return "(" + typeof v + ")"; } }

  var probes = [];
  function probe(name, fn) { probes.push([name, fn]); }

  var sheet, wb;
  function rng(a) { return sheet.Range(a); }

  // ---- environment
  probe("env.app", function () { return app.Name + " " + app.Version + " build " + app.Build; });
  probe("env.workbook", function () { wb = app.ActiveWorkbook; return wb.Name + " | " + wb.FullName + " | " + wb.Path; });
  probe("env.sheets.count", function () { return wb.Worksheets.Count; });
  probe("env.sheets.add", function () {
    app.DisplayAlerts = false;
    sheet = wb.Worksheets.Add(); sheet.Name = "probe_" + Date.now() % 100000; return sheet.Name;
  });
  probe("env.selection.address", function () { return app.Selection.Address; });
  probe("env.window.activecell", function () { return app.ActiveCell.Address; });

  // ---- read tools (get_sheets, read_range, search_data, get_selection, get_cell_ranges, analyze_range)
  probe("read.usedrange", function () { rng("A1").Value2 = "x"; return sheet.UsedRange.Address; });
  probe("read.range.address", function () { return rng("B2:D5").Address; });
  probe("read.range.address.external", function () { return rng("B2:D5").Address(true, true, 1, true); });
  probe("read.value2.scalar", function () { rng("A1").Value2 = 42; return show(rng("A1").Value2); });
  probe("write.value2.array", function () {
    rng("A1:C2").Value2 = [[1, "a", true], [2.5, "b", false]]; return show(rng("A1:C2").Value2);
  });
  probe("read.value2.is2d", function () { var v = rng("A1:C2").Value2; return Array.isArray(v) && Array.isArray(v[0]) ? "2d, base " + (v[0][0]) : "not 2d: " + show(v); });
  probe("read.single.cell.shape", function () { return show(rng("A1").Value2) + " / typeof " + typeof rng("A1").Value2; });
  probe("read.formula", function () { rng("D1").Formula = "=SUM(A1:A2)"; return rng("D1").Formula + " => " + show(rng("D1").Value2); });
  probe("read.formula.array", function () { return show(rng("A1:D1").Formula); });
  probe("read.text", function () { return rng("D1").Text; });
  probe("read.numberformat", function () { rng("A1").NumberFormat = "0.00"; return rng("A1").NumberFormat + " / text " + rng("A1").Text; });
  probe("read.valueTypes", function () { return typeof rng("B1").Value2 + " " + typeof rng("C1").Value2; });
  probe("read.rowcol.counts", function () { var r = rng("A1:C4"); return r.Rows.Count + "x" + r.Columns.Count + " row " + r.Row + " col " + r.Column; });
  probe("read.cells.item", function () { return show(sheet.Cells.Item(1, 2).Value2); });
  probe("read.hasformula", function () { return show(rng("D1").HasFormula); });
  probe("read.find", function () { var f = sheet.UsedRange.Find("b"); return f ? f.Address : "not found"; });
  probe("read.find.after.loop", function () { var f = sheet.UsedRange.Find("a"); var g = f ? sheet.UsedRange.FindNext(f) : null; return (f ? f.Address : "-") + " next " + (g ? g.Address : "-"); });
  probe("read.currentregion", function () { return rng("A1").CurrentRegion.Address; });
  probe("read.specialcells.formulas", function () { return rng("A1:D5").SpecialCells(-4123).Address; });
  probe("read.precedents", function () { return rng("D1").DirectPrecedents.Address; });
  probe("read.worksheets.names", function () { var n = []; for (var i = 1; i <= wb.Worksheets.Count; i++) n.push(wb.Worksheets.Item(i).Name); return n.join(","); });

  // ---- write tools (set_formula, clear_range, format_range, insert_rows, modify_structure, copy_to, resize, merge)
  probe("write.formula.r1c1", function () { rng("E1").FormulaR1C1 = "=RC[-1]*2"; return rng("E1").Formula; });
  probe("write.clear.contents", function () { rng("E1").ClearContents(); return show(rng("E1").Value2); });
  probe("write.clear.formats", function () { rng("A1").Interior.Color = 255; rng("A1").ClearFormats(); return rng("A1").Interior.ColorIndex; });
  probe("write.clear.all", function () { rng("E2").Value2 = 1; rng("E2").Clear(); return show(rng("E2").Value2); });
  probe("write.rows.insert", function () { sheet.Rows(2).Insert(); return show(rng("A3").Value2); });
  probe("write.rows.delete", function () { sheet.Rows(2).Delete(); return show(rng("A2").Value2); });
  probe("write.cols.insert", function () { sheet.Columns(2).Insert(); sheet.Columns(2).Delete(); return "ok"; });
  probe("write.range.insert.shift", function () { rng("A1:A2").Insert(-4121); rng("A1:A2").Delete(-4162); return "ok"; });
  probe("write.copy.destination", function () { rng("A1:C2").Copy(rng("G1")); return show(rng("G1:I2").Value2); });
  probe("write.pastespecial.values", function () { rng("A1:C2").Copy(); rng("K1").PasteSpecial(-4163); app.CutCopyMode = false; return show(rng("K1:M2").Value2); });
  probe("write.resize", function () { return rng("A1").Resize(2, 3).Address; });
  probe("write.offset", function () { return rng("A1").Offset(1, 1).Address; });
  probe("write.merge", function () { rng("P1:Q1").Merge(); var m = rng("P1").MergeCells; rng("P1:Q1").UnMerge(); return "merge " + show(m); });
  probe("write.autofit.columns", function () { sheet.Columns("A:C").AutoFit(); return sheet.Columns(1).ColumnWidth; });
  probe("write.columnwidth", function () { sheet.Columns(1).ColumnWidth = 20; return sheet.Columns(1).ColumnWidth; });
  probe("write.rowheight", function () { sheet.Rows(1).RowHeight = 30; return sheet.Rows(1).RowHeight; });
  probe("write.hide.rows", function () { sheet.Rows(5).Hidden = true; var h = sheet.Rows(5).Hidden; sheet.Rows(5).Hidden = false; return show(h); });
  probe("write.group", function () { sheet.Rows("6:7").Group(); sheet.Rows("6:7").Ungroup(); return "ok"; });

  // ---- format_range
  probe("fmt.font", function () { var f = rng("A1").Font; f.Bold = true; f.Italic = true; f.Size = 14; f.Name = "Arial"; f.Color = 16711680; f.Underline = 2; return f.Bold + " " + f.Size + " " + f.Name; });
  probe("fmt.font.strike", function () { rng("A1").Font.Strikethrough = true; return show(rng("A1").Font.Strikethrough); });
  probe("fmt.fill", function () { rng("A1").Interior.Color = 65535; return show(rng("A1").Interior.Color); });
  probe("fmt.fill.pattern", function () { rng("A1").Interior.Pattern = 1; return show(rng("A1").Interior.Pattern); });
  probe("fmt.align", function () { var r = rng("A1"); r.HorizontalAlignment = -4108; r.VerticalAlignment = -4108; r.WrapText = true; return show(r.HorizontalAlignment); });
  probe("fmt.indent", function () { rng("A1").IndentLevel = 1; return show(rng("A1").IndentLevel); });
  probe("fmt.borders.edge", function () { var b = rng("A1:B2").Borders.Item(9); b.LineStyle = 1; b.Weight = 2; b.Color = 0; return show(b.LineStyle); });
  probe("fmt.borders.all", function () { rng("A1:B2").Borders.LineStyle = 1; return show(rng("A1:B2").Borders.LineStyle); });
  probe("fmt.numberformat.array", function () { rng("A1:B2").NumberFormat = "#,##0"; return show(rng("A1").NumberFormat); });
  probe("fmt.style", function () { rng("A1").Style = "Percent"; return show(rng("A1").Style.Name); });
  probe("fmt.textorientation", function () { rng("A1").Orientation = 45; return show(rng("A1").Orientation); });
  probe("fmt.shrink", function () { rng("A1").ShrinkToFit = true; return show(rng("A1").ShrinkToFit); });
  probe("fmt.font.theme", function () { return show(rng("A1").Font.ThemeColor); });

  // ---- sort_range / filter_range
  probe("data.fill", function () { rng("S1:T1").Value2 = [["k", "v"]]; rng("S2:T5").Value2 = [["b", 2], ["a", 3], ["d", 1], ["c", 4]]; return show(rng("S1:T5").Value2.length); });
  probe("data.sort.method", function () { rng("S1:T5").Sort(rng("S1"), 1, undefined, undefined, undefined, undefined, undefined, 1); return show(rng("S2:S5").Value2); });
  probe("data.sort.object", function () {
    var s = sheet.Sort; s.SortFields.Clear(); s.SortFields.Add(rng("T2:T5"), 0, 2); s.SetRange(rng("S1:T5")); s.Header = 1; s.Apply();
    return show(rng("T2:T5").Value2);
  });
  probe("data.autofilter.on", function () { rng("S1:T5").AutoFilter(); return show(sheet.AutoFilterMode); });
  probe("data.autofilter.criteria", function () { rng("S1:T5").AutoFilter(1, "a"); return show(sheet.AutoFilter.FilterMode); });
  probe("data.autofilter.off", function () { sheet.AutoFilterMode = false; return show(sheet.AutoFilterMode); });
  probe("data.removeduplicates", function () { rng("V1:V3").Value2 = [[1], [1], [2]]; rng("V1:V3").RemoveDuplicates(1, 2); return show(rng("V1:V3").Value2); });

  // ---- find_replace
  probe("replace.range", function () { rng("A8").Value2 = "foo bar"; rng("A8").Replace("foo", "baz"); return show(rng("A8").Value2); });
  probe("replace.sheet.cells", function () { sheet.Cells.Replace("baz", "qux", 2); return show(rng("A8").Value2); });
  probe("replace.workbook.sheets", function () { return wb.Worksheets.Count; });

  // ---- conditional_format / data_validation
  probe("cf.add.cellvalue", function () { var c = rng("T2:T5").FormatConditions.Add(1, 5, "=2"); c.Interior.Color = 255; return show(rng("T2:T5").FormatConditions.Count); });
  probe("cf.add.expression", function () { rng("T2:T5").FormatConditions.Add(2, undefined, "=T2>3").Font.Color = 255; return "ok"; });
  probe("cf.databar", function () { rng("T2:T5").FormatConditions.AddDatabar(); return "ok"; });
  probe("cf.colorscale", function () { rng("T2:T5").FormatConditions.AddColorScale(3); return "ok"; });
  probe("cf.delete", function () { rng("T2:T5").FormatConditions.Delete(); return show(rng("T2:T5").FormatConditions.Count); });
  probe("dv.list", function () { var v = rng("X1").Validation; v.Delete(); v.Add(3, 1, 1, "a,b,c"); return show(v.Formula1); });
  probe("dv.whole", function () { var v = rng("X2").Validation; v.Delete(); v.Add(1, 1, 1, "1", "10"); v.ErrorMessage = "1-10"; return show(v.Formula1) + " " + show(v.Formula2); });
  probe("dv.read.type", function () { return show(rng("X1").Validation.Type); });

  // ---- manage_sheet / manage_names / page_layout / sheet_view
  probe("sheet.rename", function () { var old = sheet.Name; sheet.Name = old + "x"; return sheet.Name; });
  probe("sheet.copy", function () { sheet.Copy(undefined, sheet); var n = app.ActiveSheet.Name; app.ActiveSheet.Delete(); sheet.Activate(); return n; });
  probe("sheet.visible", function () { sheet.Visible = -1; return show(sheet.Visible); });
  probe("sheet.tabcolor", function () { sheet.Tab.Color = 255; return show(sheet.Tab.Color); });
  probe("sheet.protect", function () { sheet.Protect(); var p = sheet.ProtectContents; sheet.Unprotect(); return show(p); });
  probe("sheet.index", function () { return sheet.Index; });
  probe("sheet.activate", function () { sheet.Activate(); return app.ActiveSheet.Name; });
  probe("names.add", function () { wb.Names.Add("probeName", "=" + sheet.Name + "!$A$1"); return wb.Names.Item("probeName").RefersTo; });
  probe("names.count", function () { return wb.Names.Count; });
  probe("names.delete", function () { wb.Names.Item("probeName").Delete(); return "ok"; });
  probe("layout.pagesetup", function () { var p = sheet.PageSetup; p.Orientation = 2; p.Zoom = 80; return show(p.Orientation); });
  probe("layout.printarea", function () { sheet.PageSetup.PrintArea = "$A$1:$C$5"; return show(sheet.PageSetup.PrintArea); });
  probe("view.freeze", function () { app.ActiveWindow.FreezePanes = false; rng("A2").Select(); app.ActiveWindow.FreezePanes = true; var f = app.ActiveWindow.FreezePanes; app.ActiveWindow.FreezePanes = false; return show(f); });
  probe("view.gridlines", function () { app.ActiveWindow.DisplayGridlines = false; var g = app.ActiveWindow.DisplayGridlines; app.ActiveWindow.DisplayGridlines = true; return show(g); });
  probe("view.zoom", function () { return show(app.ActiveWindow.Zoom); });
  probe("view.scrollrow", function () { return show(app.ActiveWindow.ScrollRow); });

  // ---- objects: tables, charts, pivots, shapes, images, comments, hyperlinks
  probe("obj.listobject.add", function () { sheet.ListObjects.Add(1, rng("S1:T5"), undefined, 1).Name = "probeTable"; return show(sheet.ListObjects.Count); });
  probe("obj.listobject.read", function () { var t = sheet.ListObjects.Item(1); return t.Name + " " + t.Range.Address + " " + t.ListColumns.Count; });
  probe("obj.listobject.style", function () { sheet.ListObjects.Item(1).TableStyle = "TableStyleMedium2"; return show(sheet.ListObjects.Item(1).TableStyle.Name || sheet.ListObjects.Item(1).TableStyle); });
  probe("obj.listobject.unlist", function () { sheet.ListObjects.Item(1).Unlist(); return show(sheet.ListObjects.Count); });
  probe("obj.chart.add", function () { var co = sheet.ChartObjects().Add(300, 20, 300, 200); co.Chart.SetSourceData(rng("S1:T5")); co.Chart.ChartType = 51; return show(sheet.ChartObjects().Count); });
  probe("obj.chart.title", function () { var c = sheet.ChartObjects(1).Chart; c.HasTitle = true; c.ChartTitle.Text = "t"; return c.ChartTitle.Text; });
  probe("obj.chart.series", function () { return show(sheet.ChartObjects(1).Chart.SeriesCollection().Count); });
  probe("obj.chart.delete", function () { sheet.ChartObjects(1).Delete(); return show(sheet.ChartObjects().Count); });
  probe("obj.pivot.cache", function () { var pc = wb.PivotCaches().Create(1, rng("S1:T5")); return show(!!pc); });
  probe("obj.pivot.table", function () { var pc = wb.PivotCaches().Create(1, sheet.Name + "!R1C19:R5C20"); var pt = pc.CreatePivotTable(sheet.Range("AA1"), "probePivot"); return show(sheet.PivotTables().Count) + " " + (pt && pt.Name); });
  probe("obj.shape.add", function () { var s = sheet.Shapes.AddShape(1, 10, 10, 80, 40); s.Name = "probeShape"; return show(sheet.Shapes.Count); });
  probe("obj.shape.text", function () { var s = sheet.Shapes.Item("probeShape"); s.TextFrame2.TextRange.Text = "hi"; return s.TextFrame2.TextRange.Text; });
  probe("obj.shape.fill", function () { var s = sheet.Shapes.Item("probeShape"); s.Fill.ForeColor.RGB = 255; return show(s.Fill.ForeColor.RGB); });
  probe("obj.shape.geometry", function () { var s = sheet.Shapes.Item("probeShape"); return [s.Left, s.Top, s.Width, s.Height].join(","); });
  probe("obj.shape.line", function () { var s = sheet.Shapes.AddLine(10, 100, 100, 100); s.Name = "probeLine"; return show(s.Type); });
  probe("obj.shape.connector", function () { var a = sheet.Shapes.Item("probeShape"); var c = sheet.Shapes.AddConnector(1, 0, 0, 10, 10); c.ConnectorFormat.BeginConnect(a, 1); return show(c.Connector); });
  probe("obj.shape.delete", function () { sheet.Shapes.Item("probeShape").Delete(); return show(sheet.Shapes.Count); });
  probe("obj.comment.add", function () { rng("A1").AddComment("note"); return show(rng("A1").Comment.Text()); });
  probe("obj.comment.threaded", function () { return show(typeof rng("A1").CommentThreaded); });
  probe("obj.hyperlink", function () { sheet.Hyperlinks.Add(rng("A2"), "https://example.com"); return show(sheet.Hyperlinks.Count); });
  probe("obj.picture.add", function () {
    var p = sheet.Shapes.AddPicture("https://localhost:8765/addin/assets/icon-32.png", false, true, 10, 150, 32, 32); return show(p && p.Name);
  });
  probe("obj.picture.base64", function () {
    return show(typeof sheet.Shapes.AddPicture) + " " + show(typeof app.ActiveSheet.Shapes.AddOLEObject);
  });
  probe("obj.range.exportimage", function () { return show(typeof rng("A1:C3").CopyPicture) + " " + show(typeof sheet.Range("A1").Copy); });

  // ---- events, UI, platform plumbing the pane needs
  probe("event.api.listener", function () {
    var seen = 0;
    app.ApiEvent.AddApiEventListener("WindowSelectionChange", function () { seen++; });
    rng("B3").Select(); return "registered; " + typeof app.ApiEvent.RemoveApiEventListener;
  });
  probe("event.sheet.selectionchange.names", function () { return show(typeof app.ApiEvent) + " " + show(Object.keys ? "keys" : ""); });
  probe("event.sheet.change", function () { app.ApiEvent.AddApiEventListener("SheetChange", function () {}); return "ok"; });
  probe("ui.undo.record", function () { return show(typeof app.UndoRecord) + " " + show(typeof app.Undo); });
  probe("ui.screenupdating", function () { app.ScreenUpdating = false; app.ScreenUpdating = true; return "ok"; });
  probe("ui.calculation", function () { return show(app.Calculation) + " " + show(typeof app.Calculate); });
  probe("ui.openbrowser.window.open", function () { return show(typeof window.open) + " " + show(typeof app.OAAssist) + " " + show(typeof app.FollowHyperlink); });
  probe("ui.shell.execute", function () { return show(typeof app.Hyperlinks) + " " + show(typeof wps) + " " + show(typeof window.wps); });
  probe("ui.theme", function () { return show(typeof app.ActiveWorkbook.Theme) + " " + show(window.matchMedia ? window.matchMedia("(prefers-color-scheme: dark)").matches : "na"); });
  probe("ui.language", function () { return navigator.language + " / " + show(app.International ? app.International(1) : "na"); });
  probe("ui.localstorage", function () { localStorage.setItem("op", "1"); return localStorage.getItem("op"); });
  probe("ui.pluginstorage", function () { app.PluginStorage.setItem("opx", "1"); return app.PluginStorage.getItem("opx"); });
  probe("ui.csp.eval", function () { return show(new Function("return 7")()); });
  probe("ui.workbook.saved", function () { return show(wb.Saved) + " " + show(wb.ReadOnly); });
  probe("ui.workbook.url", function () { return show(wb.FullName) + " / " + show(wb.Path); });
  probe("ui.workbooks.count", function () { return show(app.Workbooks.Count); });
  probe("ui.window.caption", function () { return show(app.ActiveWindow.Caption); });
  probe("ui.dialog.blocking", function () { return show(typeof app.InputBox) + " " + show(typeof app.MsgBox); });
  probe("ui.range.select", function () { rng("C3").Select(); return app.Selection.Address; });
  probe("ui.range.goto", function () { app.Goto(rng("D4")); return app.Selection.Address; });
  probe("ui.shapeselection", function () { return show(typeof app.Selection.ShapeRange) + " " + show(typeof app.ActiveSheet.DrawingObjects); });

  // ---- run
  var i = 0, ok = 0, fail = 0;
  function step() {
    if (i >= probes.length) {
      try { app.DisplayAlerts = false; sheet.Delete(); app.DisplayAlerts = true; } catch (e) { report("cleanup", false, e); }
      report("summary", fail === 0, "ok=" + ok + " fail=" + fail + " total=" + probes.length);
      return;
    }
    var p = probes[i++];
    try { var v = p[1](); ok++; report(p[0], true, v); }
    catch (e) { fail++; report(p[0], false, e && e.message ? e.message : e); }
    setTimeout(step, 15);
  }
  report("start", !!app, "probes=" + probes.length + " href=" + location.href);
  if (!app) return;
  step();
})();
