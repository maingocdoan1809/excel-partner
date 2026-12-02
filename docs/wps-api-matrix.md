# WPS Spreadsheets API matrix

Measured with `docs/wps-probes/` (round 1: 136 probes, round 2: 87, round 3: 56) running inside a WPS task pane,
WPS Office 12.1.0.29681 (international, Windows). The task pane is Chromium 104 (`WpsOfficeApp/12.1.0.29681 (2c_inter,windows)` in the user agent).
"Present" means the call ran and returned a plausible value; behaviour is confirmed per tool in phase 2 by tests and a live run.

## How WPS differs from Excel (what the executor must know)

| Area | Excel (Office.js) | WPS (`window.Application`) |
|---|---|---|
| Entry | `Excel.run(ctx => ...)`, `load`/`sync` | Synchronous VBA-like calls: `Application.ActiveSheet.Range("A1").Value2` |
| `Range.Address` | property | **method**: `Range.Address()`; options as in VBA (`Address(false,false)`, `Address(true,true,1,true)` for external) |
| `Range.Value` | property | method; use `Value2` (property, works for read and write, 2-D arrays) |
| `sheet.Rows` / `sheet.Columns` | `getRow()`, `getRange("2:2")` | properties: `sheet.Rows.Item(2)`, `sheet.Columns.Item("A:C")`, `Range("2:2")`, `EntireRow`, `EntireColumn` |
| Errors in cells | `valueTypes` = `Error` | `Value2` is `null`, **`Text` holds `#DIV/0!`**: detect errors from `Text` |
| Empty cells | `""` | `null` (also for blocks: `[[null,null],...]`) |
| Mixed formatting over a range | `null` | `null` (bold, fill), `""` for `NumberFormat` |
| `SpecialCells` with no match | throws | returns `null` |
| Dates | serial numbers | serial numbers (same) |
| Selection change event | `DocumentSelectionChanged` | `ApiEvent.AddApiEventListener("SheetSelectionChange", cb)`; `WindowSelectionChange` is not a valid name |
| Cell change event | `onChanged` | `"SheetChange"` fires |
| Undo | none grouped | `Application.UndoRecord` is `undefined`; `Application.Undo()` exists |
| Pictures | base64 | `Shapes.AddPicture(url, ...)` works with an `https://` URL; a `data:` URL returns `null`. The bridge must serve the picture at a URL |
| Open a link | `Office.context.ui.openBrowserWindow` | `window.open` and `Application.OAAssist.ShellExecute` exist |
| Pane storage | `Office.context.document.settings` | `localStorage` and `Application.PluginStorage` work |
| File identity | `document.url` | `ActiveWorkbook.FullName` (full path), `Name`, `Path` |
| Speed | batched | 100,000 cells: write 209 ms, read 193 ms |
| Version | `ExcelApi x.y` sets | none; `Application.Version` is `"12.0"` for every build, so gate on build number (`Build`) or on feature probes |

## Excel tool coverage

Present = every API the tool needs was probed and exists. Partial = a part needs more work or a different technique. Missing = no usable API found.

| Status | Tools |
|---|---|
| Present | `get_selection`, `get_sheets`, `read_range`, `search_data` (Find/FindNext), `write_range`, `set_formula` (Formula, FormulaR1C1, FormulaArray), `clear_range`, `copy_to`, `format_range` (font, fill, borders, alignment, number format, orientation, shrink), `resize_range`, `merge_range`, `sort_range` (method and Sort object), `filter_range` (AutoFilter), `find_replace`, `conditional_format` (cell value, expression, data bar, colour scale), `data_validation` (list, whole number), `insert_rows`, `modify_structure` (insert/delete, hide, group, widths, heights), `manage_sheet` (add, rename, copy, delete, visibility, tab colour, protect), `manage_names`, `page_layout`, `sheet_view` (freeze panes, gridlines, zoom), `modify_table` (ListObjects), `get_objects`, `list_shapes`, `add_shape`, `add_line`, `add_connector`, `update_shape`, `delete_shapes`, `validate_flowchart` |
| Present, needs semantics check | `analyze_range`, `check_formula_consistency` (R1C1 is available), `find_errors` (must read `Text`, see above), `trace_formula` (`DirectPrecedents` present; full trace untested), `modify_chart` (add, type, title, series present), `modify_pivot_table` (cache and table creation present) |
| Partial | `set_cells` (values, formulas and formats present; notes via `AddComment` present, threaded comments exist as an object), `read_range_image` (`CopyPicture` exists; image export untested), `insert_image` (URL only, see above), `insert_sheets_from_file` (opening a file from the bridge untested), `execute_office_js` (needs a WPS equivalent that runs code with `Application`, or stays off) |
| Missing | shape selection in `get_selection` (`Selection.ShapeRange` is `undefined`), grouped undo |

## What the task pane (not the executor) needs

| Pane feature | Office.js use today | WPS replacement |
|---|---|---|
| Ready and host | `Office.onReady`, `Office.context.host` | page loads inside WPS; host comes from the add-in type (`et`) |
| Selection chip | `addHandlerAsync(DocumentSelectionChanged)` | `SheetSelectionChange` |
| File URL for history | `Office.context.document.url` | `ActiveWorkbook.FullName` |
| Theme | `Office.context.officeTheme` | `matchMedia("(prefers-color-scheme: dark)")` (reports dark in the probe; check against WPS theme) |
| Open browser (sign-in) | `Office.context.ui.openBrowserWindow` | `OAAssist.ShellExecute` or `window.open` |
| Platform and locale for the handshake | `Office.context.platform`, `displayLanguage` | fixed `"WPS"`, `navigator.language` |

## Open questions for later phases

- Writer and Presentation: not probed yet (milestone 1 is Excel only).
- Whether `SheetChange` gives enough information for the Changes list or the pane keeps relying on tool results.
- Threaded comments, `DataSeries` fill (did not fill in the probe; `FillDown` and `AutoFill` did), shape-selection events.
- Behaviour on WPS Professional or China builds, and on older WPS versions: only 12.1.0.29681 was measured.

## Status after milestone 1 (spreadsheets)

Implemented in `frontend/taskpane/wps/excel/` with the Office tools' names and arguments, and run against a generated workbook
(3 sheets incl. a hidden one, a 200-row table, formulas, `#DIV/0!` and `#N/A` cells, merged title, text-formatted number, frozen panes)
inside WPS 12.1.0.29681: 53 of 53 live checks pass; the refusal paths (overwrite, delete, merge data loss, clear) are covered by
`tests/wps-excel.test.ts` because they ask the person in Ask mode.

| State | Tools |
|---|---|
| Runs in WPS | `get_selection`, `get_sheets`, `read_range`, `search_data`, `write_range`, `set_formula`, `clear_range`, `copy_to`, `format_range`, `find_replace`, `insert_rows`, `modify_structure`, `manage_sheet`, `merge_range`, `sort_range`, `filter_range` (sheet and table filters), `create_artifact` |
| Not offered yet (API present, tool not written) | `set_cells`, `resize_range`, `get_cell_ranges`, `conditional_format`, `data_validation`, `manage_names`, `page_layout`, `sheet_view`, `modify_table`, `get_objects`, `list_shapes`, `add_shape`, `add_line`, `add_connector`, `update_shape`, `delete_shapes`, `validate_flowchart`, `modify_chart`, `modify_pivot_table`, `analyze_range`, `trace_formula`, `find_errors`, `check_formula_consistency`, `read_range_image`, `insert_image`, `insert_sheets_from_file`, `batch` |
| Cannot run in WPS | `execute_office_js` (Office.js), the testing tools (they write test results through Excel-only tools) |

Differences found while building the tools that the first rounds did not show:

- A table keeps its own filter: `Worksheet.AutoFilterMode` stays false while a table filters, so `filter_range` addresses `ListObject.AutoFilter` and `ShowAutoFilter` for a range inside a table.
- `Value2` accepts `=...` strings and stores them as formulas; assigning `null` inside a grid empties the cell, so a write with "leave this one alone" holes goes run by run.
- `Range.Text` of several cells is `null`: displayed text is read cell by cell.
- Column width: Office.js asks for pixels, WPS takes characters; the tools convert with Excel's own 7 px per character and 5 px padding.
