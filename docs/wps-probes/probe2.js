/* Spike round 2: the places where WPS differs from Excel (Rows/Columns, Address, events) and the numbers that decide the design. */
(function () {
  var out = document.getElementById("out");
  var lines = [];
  var app = window.Application;
  function report(name, ok, detail) {
    var line = "PROBE2 " + name + " " + (ok ? "OK" : "FAIL") + " " + String(detail === undefined ? "" : detail).slice(0, 400);
    lines.push(line);
    out.textContent = lines.join("\n");
    try { fetch(location.origin + "/addin/wps-report", { method: "POST", body: line }); } catch (e) { /* shown on the page */ }
  }
  function show(v) { try { return typeof v === "object" ? JSON.stringify(v) : String(v); } catch (e) { return "(" + typeof v + ")"; } }
  var probes = [];
  function probe(name, fn) { probes.push([name, fn]); }
  var sheet, wb;
  function rng(a) { return sheet.Range(a); }
  var async = [];

  probe("setup", function () { wb = app.ActiveWorkbook; app.DisplayAlerts = false; sheet = wb.Worksheets.Add(); sheet.Name = "probe2_" + Date.now() % 100000; rng("A1:C4").Value2 = [[1, 2, 3], [4, 5, 6], [7, 8, 9], [10, 11, 12]]; return sheet.Name; });

  // Rows / Columns forms
  probe("rows.prop.item.insert", function () { sheet.Rows.Item(2).Insert(); return show(rng("A3").Value2); });
  probe("rows.prop.item.delete", function () { sheet.Rows.Item(2).Delete(); return show(rng("A2").Value2); });
  probe("rows.range.string.insert", function () { sheet.Range("2:2").Insert(); sheet.Range("2:2").Delete(); return "ok"; });
  probe("rows.entirerow.insert", function () { rng("A2").EntireRow.Insert(); rng("A2").EntireRow.Delete(); return "ok"; });
  probe("cols.prop.item.insert", function () { sheet.Columns.Item(2).Insert(); sheet.Columns.Item(2).Delete(); return "ok"; });
  probe("cols.entirecolumn", function () { rng("B1").EntireColumn.Insert(); rng("B1").EntireColumn.Delete(); return "ok"; });
  probe("cols.item.letters.autofit", function () { sheet.Columns.Item("A:C").AutoFit(); return show(sheet.Columns.Item(1).ColumnWidth); });
  probe("cols.width.set", function () { sheet.Columns.Item(1).ColumnWidth = 20; return show(sheet.Columns.Item(1).ColumnWidth); });
  probe("rows.height.set", function () { sheet.Rows.Item(1).RowHeight = 30; return show(sheet.Rows.Item(1).RowHeight); });
  probe("rows.hidden", function () { sheet.Rows.Item(4).Hidden = true; var h = sheet.Rows.Item(4).Hidden; sheet.Rows.Item(4).Hidden = false; return show(h); });
  probe("rows.group", function () { sheet.Range("3:4").Rows.Group(); sheet.Range("3:4").Rows.Ungroup(); return "ok"; });
  probe("rows.count.sheet", function () { return show(sheet.Rows.Count) + " x " + show(sheet.Columns.Count); });
  probe("range.entire.address", function () { return show(rng("B2").EntireRow.Address()) + " " + show(rng("B2").EntireColumn.Address()); });

  // Address() values
  probe("addr.methods", function () {
    app.Goto(rng("B2:C3"));
    return [app.Selection.Address(), sheet.UsedRange.Address(), rng("A1:C2").Address(false, false), rng("A1").Address(true, true, 1, false), rng("B2").MergeArea.Address(), rng("A1:B2").Areas.Count].join(" | ");
  });
  probe("addr.selection.sheetname", function () { return app.Selection.Worksheet.Name + " / " + app.ActiveSheet.Name + " / " + app.ActiveCell.Address(); });
  probe("addr.currentregion", function () { return rng("A1").CurrentRegion.Address(); });
  probe("addr.specialcells.none", function () { try { return rng("A1:C4").SpecialCells(-4123).Address(); } catch (e) { return "throws: " + e.message; } });
  probe("addr.specialcells.errors", function () { rng("E1").Formula = "=1/0"; return rng("A1:F4").SpecialCells(-4123, 16).Address(); });
  probe("addr.find", function () { var f = sheet.UsedRange.Find(5); return f ? f.Address() : "none"; });
  probe("addr.usedrange.empty.sheet", function () { var s = wb.Worksheets.Add(); var a = s.UsedRange.Address(); s.Delete(); sheet.Activate(); return a; });

  // values: errors, dates, empties
  probe("val.error", function () { return show(rng("E1").Value2) + " | text " + rng("E1").Text + " | typeof " + typeof rng("E1").Value2; });
  probe("val.date", function () { rng("G1").Value2 = new Date(2024, 0, 15); return show(rng("G1").Value2) + " | text " + rng("G1").Text + " | nf " + rng("G1").NumberFormat; });
  probe("val.date.string", function () { rng("G2").Value2 = "2024-01-15"; return show(rng("G2").Value2) + " | " + typeof rng("G2").Value2; });
  probe("val.value.vs.value2", function () { return show(rng("G1").Value) + " | " + show(rng("G1").Value2); });
  probe("val.empty.cell", function () { return show(rng("Z9").Value2) + " | " + typeof rng("Z9").Value2 + " | " + show(rng("Y8:Z9").Value2); });
  probe("val.formula.array", function () { return show(rng("A1:B2").Formula); });
  probe("val.formula2", function () { return show(rng("A1").Formula2); });
  probe("val.formulaarray", function () { rng("H1:H2").FormulaArray = "=A1:A2*2"; return show(rng("H1:H2").Value2); });
  probe("val.long.text", function () { var s = new Array(40000).join("x"); rng("J1").Value2 = s; return show(String(rng("J1").Value2).length); });
  probe("val.leading.apostrophe", function () { rng("J2").Value2 = "'007"; return show(rng("J2").Value2) + " " + rng("J2").PrefixCharacter; });
  probe("val.text.format", function () { rng("J3").NumberFormat = "@"; rng("J3").Value2 = "007"; return show(rng("J3").Value2); });
  probe("val.percent.currency", function () { rng("J4").Value2 = 0.256; rng("J4").NumberFormat = "0.0%"; return rng("J4").Text; });

  // mixed formats (get_cell_ranges / read format)
  probe("mixed.font.bold", function () { rng("A1").Font.Bold = true; return show(rng("A1:A2").Font.Bold); });
  probe("mixed.fill", function () { rng("A1").Interior.Color = 255; return show(rng("A1:A2").Interior.Color); });
  probe("mixed.numberformat", function () { return show(rng("A1:J4").NumberFormat); });
  probe("mixed.hasformula", function () { return show(rng("A1:E1").HasFormula); });

  // performance
  probe("perf.write.5000", function () {
    var a = [], r, c; for (r = 0; r < 500; r++) { var row = []; for (c = 0; c < 10; c++) row.push(r * c); a.push(row); }
    var t = Date.now(); sheet.Range("A10:J509").Value2 = a; return "write 5000 cells " + (Date.now() - t) + "ms";
  });
  probe("perf.read.5000", function () { var t = Date.now(); var v = sheet.Range("A10:J509").Value2; return "read 5000 cells " + (Date.now() - t) + "ms rows=" + v.length; });
  probe("perf.write.100000", function () {
    var a = [], r, c; for (r = 0; r < 5000; r++) { var row = []; for (c = 0; c < 20; c++) row.push(r + c); a.push(row); }
    var t = Date.now(); sheet.Range("A600:T5599").Value2 = a; return "write 100000 cells " + (Date.now() - t) + "ms";
  });
  probe("perf.read.100000", function () { var t = Date.now(); var v = sheet.Range("A600:T5599").Value2; return "read 100000 cells " + (Date.now() - t) + "ms rows=" + v.length; });
  probe("perf.formula.read.5000", function () { var t = Date.now(); var v = sheet.Range("A10:J509").Formula; return "read formulas " + (Date.now() - t) + "ms"; });
  probe("perf.usedrange", function () { return sheet.UsedRange.Address() + " rows " + sheet.UsedRange.Rows.Count; });

  // fill / series
  probe("fill.down", function () { rng("L1").Value2 = 1; rng("L1:L5").FillDown(); return show(rng("L1:L5").Value2); });
  probe("fill.autofill", function () { rng("M1:M2").Value2 = [[1], [2]]; rng("M1:M2").AutoFill(rng("M1:M6")); return show(rng("M1:M6").Value2); });
  probe("fill.series", function () { rng("N1").Value2 = 1; rng("N1:N5").DataSeries(1, 0, 1); return show(rng("N1:N5").Value2); });

  // pictures from bytes (insert_image gets base64 from the bridge)
  probe("pic.dataurl", function () {
    var png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
    var p = sheet.Shapes.AddPicture("data:image/png;base64," + png, false, true, 10, 10, 20, 20); return show(p && p.Name);
  });
  probe("pic.localfile.fromTemp", function () { return show(typeof app.Env) + " " + show(typeof app.GetOpenFilename) + " " + show(typeof app.TempPath); });
  probe("pic.sheet.shapes.count", function () { return show(sheet.Shapes.Count); });
  probe("pic.cellpicture", function () { var s = sheet.Shapes.Item(sheet.Shapes.Count); return [s.Left, s.Top, s.Width, s.Height, s.Type, s.TopLeftCell.Address()].join(","); });
  probe("pic.alttext", function () { var s = sheet.Shapes.Item(sheet.Shapes.Count); s.AlternativeText = "alt"; return show(s.AlternativeText); });

  // events
  var names = ["WindowSelectionChange", "SheetSelectionChange", "SelectionChange", "WorkbookOpen", "WorkbookActivate", "WindowActivate", "WindowDeactivate",
    "SheetActivate", "SheetChange", "SheetCalculate", "WorkbookBeforeSave", "WorkbookBeforeClose", "NewWorkbook", "WorkbookNewSheet", "SheetBeforeDoubleClick",
    "SheetBeforeRightClick", "SheetFollowHyperlink", "WorkbookAfterSave", "DocumentOpen", "NewDocument", "DocumentBeforeClose", "WorkbookDeactivate"];
  names.forEach(function (n) {
    probe("event.name." + n, function () { app.ApiEvent.AddApiEventListener(n, function () {}); return "valid"; });
  });
  probe("event.fire.sheetselection", function () {
    var valid = ["SheetSelectionChange", "WindowSelectionChange", "SelectionChange"]; var used = [];
    valid.forEach(function (n) { try { app.ApiEvent.AddApiEventListener(n, function () { async.push(n); }); used.push(n); } catch (e) { /* not valid */ } });
    rng("C3").Select(); rng("D4").Select(); return "listening " + used.join(",");
  });
  probe("event.fire.sheetchange", function () { try { app.ApiEvent.AddApiEventListener("SheetChange", function () { async.push("SheetChange"); }); } catch (e) { return "no: " + e.message; } rng("Z20").Value2 = 1; return "armed"; });
  probe("event.remove", function () { return show(typeof app.ApiEvent.RemoveApiEventListener); });
  probe("event.workbook.sheetselection", function () { return show(typeof wb.SheetSelectionChange) + " " + show(typeof wb.OnSelectionChange); });

  // platform plumbing
  probe("plat.oaassist", function () { return app.OAAssist ? Object.keys(app.OAAssist).slice(0, 40).join(",") : "none"; });
  probe("plat.oaassist.shell", function () { return show(typeof (app.OAAssist && app.OAAssist.ShellExecute)); });
  probe("plat.pane.size", function () { return window.innerWidth + "x" + window.innerHeight + " dpr " + window.devicePixelRatio; });
  probe("plat.userAgent", function () { return navigator.userAgent; });
  probe("plat.keys.app", function () { var k = []; for (var p in app) k.push(p); return k.length + " " + k.slice(0, 60).join(","); });
  probe("plat.undo", function () { return show(typeof app.Undo) + " " + show(typeof app.CommandBars) + " " + show(typeof app.Run) + " " + show(typeof app.ActiveWorkbook.UndoClear); });
  probe("plat.save", function () { return show(typeof wb.Save) + " " + show(typeof wb.SaveAs) + " " + show(wb.Saved); });
  probe("plat.clipboard", function () { return show(navigator.clipboard ? "yes" : "no"); });
  probe("plat.wps.object", function () { return show(typeof window.wps) + " " + (window.wps ? Object.keys(window.wps).slice(0, 30).join(",") : ""); });
  probe("plat.jsapi.version", function () { return show(app.Version) + " " + show(app.Build) + " " + show(app.OperatingSystem) + " " + show(app.Path); });

  var i = 0, ok = 0, fail = 0;
  function finish() {
    try { app.DisplayAlerts = false; sheet.Delete(); app.DisplayAlerts = true; } catch (e) { report("cleanup", false, e); }
    report("events.received", true, show(async));
    report("summary", fail === 0, "ok=" + ok + " fail=" + fail + " total=" + probes.length);
  }
  function step() {
    if (i >= probes.length) { setTimeout(finish, 1500); return; }
    var p = probes[i++];
    try { var v = p[1](); ok++; report(p[0], true, v); }
    catch (e) { fail++; report(p[0], false, e && e.message ? e.message : e); }
    setTimeout(step, 20);
  }
  report("start", !!app, "probes=" + probes.length);
  if (app) step();
})();
