/* Spike round 3: how WPS stores what the write tools hand it (formulas, nulls, mixed grids) and how errors read back. */
(function () {
  var out = document.getElementById("out");
  var app = window.Application;
  var lines = [];
  function report(name, ok, detail) {
    var line = "PROBE3 " + name + " " + (ok ? "OK" : "FAIL") + " " + String(detail === undefined ? "" : detail).slice(0, 500);
    lines.push(line); out.textContent = lines.join("\n");
    try { fetch(location.origin + "/addin/wps-report", { method: "POST", body: line }); } catch (e) { /* shown */ }
  }
  function show(v) { try { return JSON.stringify(v); } catch (e) { return "(" + typeof v + ")"; } }
  var sheet, wb, probes = [];
  function probe(n, f) { probes.push([n, f]); }
  function rng(a) { return sheet.Range(a); }

  probe("setup", function () { wb = app.ActiveWorkbook; app.DisplayAlerts = false; sheet = wb.Worksheets.Add(); sheet.Name = "p3_" + Date.now() % 100000; return sheet.Name; });
  probe("value2.formula.string", function () { rng("A1:A2").Value2 = [[2], [3]]; rng("B1").Value2 = "=SUM(A1:A2)"; return show([rng("B1").Value2, rng("B1").HasFormula, rng("B1").Formula]); });
  probe("value2.mixed.grid", function () { rng("D1:F2").Value2 = [[1, "x", "=D1+1"], [true, "=E1&\"y\"", 2.5]]; return show([rng("D1:F2").Value2, rng("D1:F2").Formula]); });
  probe("value2.null.in.grid", function () { rng("H1:I1").Value2 = [["keep", "keep2"]]; rng("H1:I1").Value2 = [["new", null]]; return show(rng("H1:I1").Value2); });
  probe("value2.undefined.in.grid", function () { rng("H2:I2").Value2 = [["keep", "keep2"]]; rng("H2:I2").Value2 = [["new", undefined]]; return show(rng("H2:I2").Value2); });
  probe("formula.2d.assign", function () { rng("K1:L2").Formula = [["=1+1", "text"], ["5", "=K1*2"]]; return show([rng("K1:L2").Value2, rng("K1:L2").Formula]); });
  probe("value2.empty.string", function () { rng("M1").Value2 = "z"; rng("M1").Value2 = ""; return show([rng("M1").Value2, rng("M1").Formula]); });
  probe("text.multi", function () { return show(rng("A1:B2").Text); });
  probe("text.cell.loop", function () { return show([rng("A1:B2").Cells.Item(1, 1).Text, rng("A1:B2").Cells.Item(2, 2).Text]); });
  probe("error.formula", function () { rng("N1").Formula = "=1/0"; rng("N2").Value2 = "#N/A"; return show([rng("N1").Value2, rng("N1").Text, rng("N2").Value2, rng("N2").Text, rng("N2").HasFormula]); });
  probe("error.specialcells.formula", function () { return rng("N1:N5").SpecialCells(-4123, 16).Address(); });
  probe("error.specialcells.constants", function () { try { return rng("N1:N5").SpecialCells(2, 16).Address(); } catch (e) { return "throws " + e.message; } });
  probe("error.specialcells.areas", function () { var r = rng("A1:N5").SpecialCells(-4123, 16); var a = []; for (var i = 1; i <= r.Areas.Count; i++) a.push(r.Areas.Item(i).Address()); return a.join("|"); });
  probe("error.iserror", function () { rng("O1").Formula = "=ISERROR(N1)"; return show(rng("O1").Value2); });
  probe("text.multi.error", function () { return show(rng("N1:N2").Text); });
  probe("value.types.dates", function () { rng("P1").Value2 = 45305; rng("P1").NumberFormat = "yyyy-mm-dd"; return show([rng("P1").Value2, rng("P1").Text]); });
  probe("text.numberformat.mixed", function () { rng("Q1:Q2").Value2 = [[0.5], [1234.5]]; rng("Q1").NumberFormat = "0%"; return show([rng("Q1:Q2").Text, rng("Q1").Text, rng("Q2").Text]); });
  probe("range.cells.count", function () { return show(rng("A1:C3").Cells.Count) + " " + show(rng("A:A").Cells.Count); });
  probe("entire.column.range", function () { var r = rng("D:D"); return show([r.Row, r.Column, r.Rows.Count, r.Columns.Count, r.Address(false, false)]); });
  probe("entire.row.range", function () { var r = rng("3:3"); return show([r.Row, r.Column, r.Rows.Count, r.Columns.Count, r.Address(false, false)]); });
  probe("range.getcell.resize", function () { var r = rng("B2").Cells.Item(1, 1).Resize(2, 3); return r.Address(false, false); });
  probe("sheet.index.id", function () { return show([sheet.Index, sheet.CodeName, typeof sheet.Name]); });
  probe("sheet.by.index.name", function () { return show([wb.Worksheets.Item(1).Name, wb.Worksheets.Item(sheet.Name).Index]); });
  probe("sheet.visible.state", function () { return show([sheet.Visible, wb.Worksheets.Item(1).Visible]); });
  probe("font.color.bgr", function () { rng("A1").Font.Color = 255; rng("A1").Interior.Color = 16711680; return show([rng("A1").Font.Color, rng("A1").Interior.Color]); });
  probe("borders.edges", function () { var r = rng("A1:B2"); [7, 8, 9, 10, 11, 12].forEach(function (i) { r.Borders.Item(i).LineStyle = 1; }); return show(r.Borders.Item(12).LineStyle); });
  probe("borders.none", function () { rng("A1:B2").Borders.LineStyle = -4142; return show(rng("A1").Borders.Item(9).LineStyle); });
  probe("underline.constant", function () { rng("A1").Font.Underline = 2; rng("A1").Font.Underline = -4142; return show(rng("A1").Font.Underline); });
  probe("columnwidth.units", function () { sheet.Columns.Item(1).ColumnWidth = 12; return show([sheet.Columns.Item(1).ColumnWidth, sheet.Columns.Item(1).Width]); });
  probe("autofit.range", function () { rng("A1:B2").Columns.AutoFit(); return show(sheet.Columns.Item(1).ColumnWidth); });
  probe("sort.keys", function () {
    rng("S1:T4").Value2 = [["k", "v"], ["b", 2], ["a", 3], ["c", 1]];
    var s = sheet.Sort; s.SortFields.Clear(); s.SortFields.Add(rng("T1:T4"), 0, 1); s.SetRange(rng("S1:T4")); s.Header = 1; s.MatchCase = false; s.Apply();
    return show(rng("S1:T4").Value2);
  });
  probe("autofilter.values", function () { rng("S1:T4").AutoFilter(2, ["1", "3"], 7); return show([sheet.AutoFilterMode, sheet.FilterMode]); });
  probe("autofilter.conditions", function () { sheet.AutoFilterMode = false; rng("S1:T4").AutoFilter(2, ">1", 1, "<3"); return show(sheet.FilterMode); });
  probe("autofilter.clear", function () { sheet.AutoFilter.ShowAllData(); return show(sheet.FilterMode); });
  probe("autofilter.reapply", function () { sheet.AutoFilter.ApplyFilter(); sheet.AutoFilterMode = false; return "ok"; });
  probe("find.options", function () { var f = rng("S1:T4").Find("a", undefined, -4163, 1, 1, 1, false); return f ? f.Address(false, false) : "none"; });
  probe("replace.options", function () { rng("U1").Value2 = "Foo foo"; rng("U1").Replace("foo", "bar", 2, 1, false); return show(rng("U1").Value2); });
  probe("merge.across", function () { rng("W1:X2").Merge(true); var m = rng("W1").MergeCells; rng("W1:X2").UnMerge(); return show(m); });
  probe("copy.formulas.only", function () { rng("A1:B2").Copy(); rng("Z1").PasteSpecial(-4123); app.CutCopyMode = false; return show(rng("Z1:AA2").Formula); });
  probe("copy.destination.repeat", function () { rng("B1").Value2 = 1; rng("B1").Copy(rng("B3:B6")); return show(rng("B3:B6").Value2); });
  probe("insert.shift.rows", function () { rng("5:6").Insert(-4121); return "ok"; });
  probe("delete.shift.cols", function () { rng("C:D").Delete(-4159); return "ok"; });
  probe("hide.cols", function () { rng("B:B").EntireColumn.Hidden = true; var h = rng("B:B").EntireColumn.Hidden; rng("B:B").EntireColumn.Hidden = false; return show(h); });
  probe("group.cols", function () { rng("B:C").Columns.Group(); rng("B:C").Columns.Ungroup(); return "ok"; });
  probe("outline.levels", function () { sheet.Outline.ShowLevels(1, 0); return "ok"; });
  probe("freeze.rows", function () { app.ActiveWindow.FreezePanes = false; app.ActiveWindow.SplitColumn = 0; app.ActiveWindow.SplitRow = 2; app.ActiveWindow.FreezePanes = true; var r = [app.ActiveWindow.SplitRow, app.ActiveWindow.SplitColumn]; app.ActiveWindow.FreezePanes = false; return show(r); });
  probe("sheet.add.after", function () { var s = wb.Worksheets.Add(undefined, sheet); var n = s.Name; var idx = s.Index; s.Delete(); return show([n, idx]); });
  probe("sheet.move", function () { sheet.Move(wb.Worksheets.Item(1)); return show(sheet.Index); });
  probe("sheet.duplicate.name", function () { sheet.Copy(undefined, sheet); var s = app.ActiveSheet; s.Name = "dup_" + Date.now() % 1000; var n = s.Name; s.Delete(); sheet.Activate(); return n; });
  probe("sheet.tabcolor.none", function () { sheet.Tab.Color = 255; sheet.Tab.ColorIndex = -4142; return show(sheet.Tab.ColorIndex); });
  probe("usedrange.after.writes", function () { return sheet.UsedRange.Address(false, false); });
  probe("selection.range.values", function () { sheet.Activate(); rng("A1:B2").Select(); return show([app.Selection.Address(false, false), app.Selection.Rows.Count, app.Selection.Columns.Count, app.Selection.Row, app.Selection.Column]); });
  probe("selection.type.shape", function () { return show([typeof app.Selection.Address, app.Selection.Count]); });
  probe("listobjects.headers", function () { return show(sheet.ListObjects.Count); });
  probe("saved.flag", function () { return show(wb.Saved); });
  probe("unprotect.state", function () { return show(sheet.ProtectContents); });

  var i = 0, ok = 0, fail = 0;
  function step() {
    if (i >= probes.length) {
      try { app.DisplayAlerts = false; sheet.Delete(); } catch (e) { report("cleanup", false, e); }
      report("summary", fail === 0, "ok=" + ok + " fail=" + fail + " total=" + probes.length); return;
    }
    var p = probes[i++];
    try { var v = p[1](); ok++; report(p[0], true, v); } catch (e) { fail++; report(p[0], false, e && e.message ? e.message : e); }
    setTimeout(step, 15);
  }
  report("start", !!app, "probes=" + probes.length);
  if (app) step();
})();
