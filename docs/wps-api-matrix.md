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

- Writer and Presentation: measured live through the debug route (`scripts/tool-call.ts`-style calls to a connected pane), see the last section.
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
| Runs in WPS | `get_selection`, `get_sheets`, `read_range`, `search_data`, `write_range`, `set_formula`, `clear_range`, `copy_to`, `format_range`, `find_replace`, `insert_rows`, `modify_structure`, `manage_sheet`, `merge_range`, `sort_range`, `filter_range` (sheet and table filters), `create_artifact`; measured live in milestone 1 |
| Written against the VBA object model, covered by `tests/wps-excel.test.ts` with a fake, **not yet run in a live WPS** | `set_cells`, `resize_range`, `conditional_format`, `data_validation`, `manage_names`, `page_layout`, `sheet_view`, `modify_chart`, `modify_table`, `modify_pivot_table`, `get_objects`, `get_cell_ranges`, `analyze_range`, `trace_formula`, `find_errors`, `check_formula_consistency`, `list_shapes`, `add_shape`, `update_shape`, `delete_shapes`, `add_line`, `add_connector`, `validate_flowchart`, `insert_image`, `insert_sheets_from_file`, `read_range_image`, `record_test_results`, `execute_office_js`; `batch` is the bridge's own and runs these |
| Different in WPS | `execute_office_js` runs WPS script instead of Office.js: an async function of `Application`, `workbook` and `sheet` (the bridge describes it that way to a WPS pane, `RUNTIME_OVERRIDES` in `shared/src/host-overrides.ts`); `record_test_results` plans with the executor's own `planRecord` and writes through VBA. `tests/wps-excel.test.ts` checks that every Excel tool is either run by the pane or answered by the bridge |

Differences found while building the tools that the first rounds did not show:

- A table keeps its own filter: `Worksheet.AutoFilterMode` stays false while a table filters, so `filter_range` addresses `ListObject.AutoFilter` and `ShowAutoFilter` for a range inside a table.
- `Value2` accepts `=...` strings and stores them as formulas; assigning `null` inside a grid empties the cell, so a write with "leave this one alone" holes goes run by run.
- `Range.Text` of several cells is `null`: displayed text is read cell by cell.
- Charts are `ChartObjects().Add(left, top, width, height)` then `Chart.SetSourceData`; the Office chart kinds with no VBA number (waterfall, histogram, treemap, sunburst, funnel, box and whisker) are refused with `unsupported`.
- Writer: a paragraph that holds a field (a hyperlink, a date) reports its text without the field code, but the document's character positions count the code, so positions worked out from paragraph texts drift there; the anchor tools locate text with `Range.Find` when the positions do not hold it. A comment and each of its replies are separate items of one flat `Comments` list, newest first, and an item's `Replies` are the older ones of its thread; the tools rebuild the thread (id = its place in the document). A cursor that is not in the body (a footnote, a header) is replaced by the end of the body for tools that write at the selection. Comment replies, tables, TOC (as a `TOC` field), content controls, inline pictures, tracked changes and headers/footers all work as in VBA.
- Presentation: shapes are added with `AddTextbox`/`AddShape`/`AddConnector`/`AddTable`/`AddPicture`; a connector or line reports `Type` of an auto-shape, so the tools use `Shape.Connector` to call it a Line. `Slide.Export(path, "PNG", w, h)` renders a slide (the bridge reads the file back); there is no slide-to-.pptx export, which is why `edit_slide_xml` is refused.
- Files: the bridge and WPS share a disk, so a pane that says `clientInfo.localFiles` is handed a picture (`Shapes.AddPicture(path)`) or a workbook (`Workbooks.Open(path, , True)`, then `Worksheet.Copy`) as a file in `<data folder>scratch` instead of base64, and for `read_range_image` is given a path to write: `CopyPicture`, `ChartObjects.Add`, `Chart.Paste`, `Chart.Export(path, "PNG")`. The bridge reads back only the path it issued and removes every file after the call. WPS refuses a `data:` URL for pictures, which is why a file is used.
- Shapes: `Shapes.AddShape(MsoAutoShapeType, ...)`, `AddTextbox`, `AddLine`, `AddConnector`; connection sites count from 1 in VBA and from 0 in the tools, so the tools add one. `get_selection` still cannot report a selected shape.
- Tables are list objects (`ListObjects.Add`, `Unlist` keeps the data); pivot tables are `PivotCaches().Create` then `CreatePivotTable`, fields are placed with `PivotField.Orientation` and `AddDataField`.
- `trace_formula` uses `DirectPrecedents` / `DirectDependents`, which throw when there is nothing to follow; the audits (`find_errors`, `check_formula_consistency`) are the executor's own, fed by the WPS scan.
- A formula rule of `FormatConditions.Add` is relative to the selected cell, so `conditional_format` selects the first cell of the range while it adds and then puts the selection back.
- Column width: Office.js asks for pixels, WPS takes characters; the tools convert with Excel's own 7 px per character and 5 px padding.

## Writer and Presentation (milestone 2)

Implemented in `frontend/taskpane/wps/word/` and `frontend/taskpane/wps/powerpoint/` with the Word and PowerPoint tools' names and
arguments, and covered by `tests/wps-word.test.ts` and `tests/wps-powerpoint.test.ts` against fakes of the object model
(`tests/support/fake-wps-writer.ts`, `fake-wps-presentation.ts`). **Not yet run inside a live WPS**: the calls are the VBA-compatible
ones (`ActiveDocument.Paragraphs`, `Range.InsertAfter`, `Slides.AddSlide`, `NotesPage.Shapes.Placeholders`, ...), so round 4 of
`docs/wps-probes/` has to confirm them before this counts as measured.

| Application | Runs in WPS | Not offered yet |
|---|---|---|
| Writer | Every Word tool: reading, `edit_doc_text`, `edit_doc_paragraphs`, `edit_doc_list`, `collapse_blank_paragraphs`, `propose_doc_edits`, comments (`read_comments`, `add_comment`, `reply_comment`, `resolve_comment`), tracked changes (`read_tracked_changes`, `accept_reject_changes`, `set_track_changes`), `apply_style`, `insert_table`, `edit_table`, `manage_content_controls`, `manage_doc_pictures`, `insert_image`, fields and TOC, `insert_hyperlink`, `insert_bookmark`, `manage_headers_footers`, `insert_footnote`, `set_page_layout`, `execute_office_js` (WPS script). Measured live except `propose_doc_edits` (it needs the review card) | nothing |
| Presentation | Every PowerPoint tool: reading, `add_slide`, `edit_slide_text`, notes, `duplicate_slide`, `move_slide`, `modify_presentation_structure`, `insert_slide_element`, `remove_slide_element`, `update_slide_shape`, `insert_slide_table`, `edit_slide_table`, `set_slide_background`, `set_shape_alt_text`, `set_slide_hyperlink`, `set_shape_zorder`, `group_shapes`, `ungroup_shapes`, `align_shapes`, `verify_slides`, `verify_slide_visual`, `export_slide_image`, `insert_image`, `execute_office_js` (WPS script). Measured live | `edit_slide_xml` answers that WPS cannot export a slide as .pptx and points to `execute_office_js` |

Things round 4 has to settle:

- `Application.Name` of Writer and Presentation (`wpsHost()` matches `word|writer` and `power point|presentation`).
- Writer: `Paragraph.OutlineLevel`, `Paragraph.Style` (object or name), `Range.Information(12)`, `Range.InsertAfter` at a collapsed range, whether a paragraph mark typed into a paragraph copies its style (the insert and replace code relies on it), and `Range.Text` of a range that holds a field. `edit_doc_text` checks that a range holds the text it found before it changes it, so a wrong position fails instead of cutting other text.
- Presentation: `Shape.Id` and `SlideID` staying put across moves, `Slide.Duplicate()` returning a range, `Slides.AddSlide` taking a `CustomLayout` from `Designs(n).SlideMaster.CustomLayouts`, the notes placeholder being item 2 of `NotesPage.Shapes.Placeholders`, `ActiveWindow.Selection.Type` values.
