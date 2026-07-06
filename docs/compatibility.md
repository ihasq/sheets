# Compatibility Envelope

This repository is implementing the maximum requirements in `pasted-text-1.txt` incrementally.

## Implemented in this slice

- Vite, React, TypeScript, and Fluent UI React v9 application shell.
- SVG-only virtualized spreadsheet viewport for cell area, row headers, column headers, selection, fill handle, freeze indicators, and editing overlay.
- Sparse workbook model with logical Excel limits of 1,048,576 rows and 16,384 columns.
- Signal-like cell objects with dependency and dependent edges, dirty propagation, batch recalculation, and `useSyncExternalStore` snapshots.
- ESM cell function modules and registry for `SUM`, `AVERAGE`, `CONCAT`, and volatile `NOW`.
- Logical `IF`, `AND`, `OR`, and `NOT` ESM function modules and scalar comparison operators (`=`, `<>`, `<`, `>`, `<=`, `>=`) in formula evaluation.
- Dynamic-array ESM function modules for `SEQUENCE` and `TRANSPOSE`, with sparse spill-cell materialization and `#SPILL!` blocker detection.
- Formula parser/evaluator support for rectangular Excel-style array constants such as `{1,2;"A","B"}`, absolute A1 references, absolute/relative R1C1 references, quoted sheet-qualified references, workbook and sheet-scoped defined names, comparison expressions, and dependency tracking inside array/name expressions.
- Unsupported loaded formulas fail closed by preserving their workbook cached values instead of aborting file open.
- File System Access API primary path for open/save/save-as, with input/download fallback.
- Minimal `.xlsx`, `.xlsm`, `.csv`, `.tsv`, and JSON import/export paths.
- Multi-worksheet SpreadsheetML import/export, with each worksheet stored as a separate `xl/worksheets/sheetN.xml` part.
- Multi-worksheet workbooks expose sheet tabs and allow switching the active worksheet in the SVG viewport.
- Workbook-level and sheet-scoped SpreadsheetML defined-name import/export for named ranges and formula/constants, including `localSheetId` round-trip.
- SpreadsheetML table metadata import/export through worksheet `tableParts`, table relationships, and `xl/tables/tableN.xml` parts.
- Workbook date-system and calculation-setting import/export for `workbookPr`/`calcPr`, with manual mode deferring dependent recalculation until the Recalculate command.
- Formulas ribbon calculation mode selector for Automatic/Manual calculation, with manual mode leaving dependent formulas dirty until Calculate and saving `calcPr calcMode="manual"`.
- SpreadsheetML stylesheet preservation and per-cell `s` style-index import/export, including styled blank cells.
- SpreadsheetML cell style rendering for loaded `cellXfs` font/fill/border/number-format references, including solid fills, font color, bold, italic, underline, basic border lines, basic decimals, percent, currency, and date serial display in the SVG viewport.
- Cell Format dialog for applying built-in number-format presets to the active cell, cloning existing `cellXfs` entries so loaded font, fill, and border choices are retained while the new `styleId` round-trips through saved `.xlsx` files.
- Home ribbon Alignment group for left/center/right alignment, Wrap Text, Merge & Center, and Unmerge, with `xf/alignment` style generation, SVG text-anchor/wrapped `tspan` rendering, and saved `.xlsx` merge-cell/alignment round-trip.
- Page Layout ribbon controls for page orientation, paper size, margin presets, and print gridlines, round-tripping SpreadsheetML `printOptions`, `pageMargins`, and `pageSetup` attributes.
- SpreadsheetML worksheet `autoFilter` range import/export.
- SpreadsheetML conditional-formatting block import/export, preserving `sqref`, attributes, and child rule XML.
- Home ribbon conditional-formatting dialog for the representative cell-value "greater than" rule, including dxf fill/text styling, SVG rendering, value-dependent evaluation, and xlsx save round-trip.
- SpreadsheetML worksheet data-validation rule import/export, preserving `sqref`, attributes, and `formula1`/`formula2` bodies.
- Data Validation dialog for active-cell list, decimal-between, and whole-number-between validation, with values enforced on direct edits and paste before history is recorded, and saved back through SpreadsheetML `dataValidations`.
- SpreadsheetML workbook and sheet protection metadata import/export for `workbookProtection` and `sheetProtection` attributes.
- Review-ribbon sheet protection controls for protecting/unprotecting the active sheet, with protected sheets rejecting user edits through the shared cell-edit path and round-tripping `sheetProtection` in saved `.xlsx` files.
- Unsupported Open XML part preservation for non-regenerated ZIP parts, plus content-type and workbook/package relationship carry-forward for preserved parts such as `vbaProject.bin`.
- SpreadsheetML row height, column width, hidden rows/columns, merged-cell ranges, and frozen pane metadata import/export.
- SVG viewport layout now reflects row height, column width, hidden rows/columns, merged-cell spans, and model-defined freeze pane lines.
- Find, replace, replace-all, and A1/sheet-qualified go-to commands in the side panel, with SVG search-match and active-match highlights.
- Active-row and active-column layout controls for row height, column width, hide row, hide column, and unhide all, plus direct SVG row/column header drag resizing reflected in the SVG viewport and saved `.xlsx` metadata.
- Active-row and active-column insert/delete controls shift sparse cell values, row/column metadata, hidden rows/columns, notes, merged ranges, auto-filter ranges, and table ranges.
- SVG cell context menu for active-cell row/column insert, delete, hide, freeze panes, and unfreeze panes commands, plus SVG row/column header context menus for insert, delete, hide, selective adjacent unhide, and unhide-all layout commands.
- SVG row headers, column headers, and corner header select full rows, full columns, and the full logical sheet while still rendering only visible cells.
- Excel-style Fluent UI ribbon shell with Quick Access Toolbar, File/Home/Insert/Page Layout/Formulas/Data/Review/View/Developer tabs, grouped command panels, and a separate formula bar/name box row.
- View ribbon controls can freeze panes above/left of the active cell, freeze the top row, freeze the first column, and unfreeze panes, with the SVG viewport retaining frozen rows/columns while scrolling.
- Selection, fill-handle, and spill-range decorations are clipped to the visible cell area so they do not remain as detached fixed overlays while scrolling.
- Active-column filter, clear-filter, and used-range sort ascending/descending controls, reflected through SVG row visibility and reordered cell values.
- SVG spill-range display now uses the formula anchor's actual materialized spill range.
- Cell notes/comments with active-cell editing, diagnostics count, SVG corner indicators, and SpreadsheetML comment-part import/export.
- Local Font Access API permission-gated metadata enumeration.
- Macro execution boundary using a dedicated module worker, capability-shaped workbook API, timeout termination, manifest checks, and a fixed `oxc-wasm` import contract for TypeScript transforms.
- Keyboard navigation for arrows, Shift+arrows, Ctrl/Cmd+arrows, Enter, Tab, F2, Delete/Backspace, Ctrl/Cmd+Z, and Ctrl/Cmd+Y.
- Clipboard copy/cut/paste for plain text, TSV, and sanitized HTML tables, including internal HTML serialization for selected ranges.
- Command-unit undo/redo for direct edits, paste/clear operations, and macro write batches.
- Puppeteer smoke E2E for SVG grid rendering, Excel-style ribbon tab/command operation, cell-format dialog number-format save round-trip, Home-ribbon alignment wrap/merge save round-trip, Page Layout print setup save round-trip, Formulas-ribbon manual calculation save round-trip, Home-ribbon conditional-formatting save round-trip, Data-ribbon list and decimal validation enforcement/save round-trips, View-ribbon freeze-pane shortcut rendering/save round-trip, SVG header context-menu and drag-resize save round-trips, Review-ribbon sheet protection enforcement and save round-trip, formula-bar edits with dependent recalculation, R1C1 formula entry, IF/comparison and AND/NOT formula entry, and comment indicator updates.
- Documentation of unsupported or partial areas.

## Partial or planned

- The Open XML layer currently handles core workbook/sheet/shared-string/cell value and formula parts, workbook-level and sheet-scoped defined names, basic table metadata parts, stylesheet/style-index preservation, selected sheet layout metadata, worksheet auto-filter ranges, conditional-formatting rule XML, worksheet data-validation rules, workbook/sheet protection metadata, note comment XML parts, and preserves unsupported ZIP parts where possible. It does not yet semantically edit table UI/structured references, the full Excel conditional-formatting rule catalog beyond the cell-value greater-than rule, filter criteria, data-validation types beyond list and numeric-between rules, passworded protection workflows, per-permission protection options, drawing anchors, charts, threaded comments, or VBA projects.
- Style rendering currently resolves loaded `cellXfs` font, fill, basic border, basic number-format references, horizontal/vertical alignment, and wrap-text hints for SVG display, and the Cell Format dialog can apply built-in number formats. Complex Excel format sections/conditions/colors/fractions/scientific formats, full locale-aware date/time tokens, indentation, rotation, shrink-to-fit, diagonal borders, theme/tint color resolution, rich text runs, and full font/fill/border editing remain planned.
- Cell comments currently round-trip plain note text and authors through SpreadsheetML comment parts. VML note shape anchors, rich comment formatting, and threaded comment import/export remain planned.
- Formula parsing supports common A1 references, absolute references, absolute/relative R1C1 references, sheet-qualified references, workbook and sheet-scoped defined names, ranges, arithmetic, comparisons, string literals, array constants, function calls, and a small logical/dynamic-array function subset. Unsupported formulas can remain loaded with cached values, but full Excel grammar, structured references, 3D references, localized formula names, legacy array formulas, and iterative circular calculation evaluation remain planned.
- Calculation controls currently expose Automatic and Manual workbook calculation. Sheet/range-scoped calculation UI, iterative circular evaluation, cancellation, progress reporting, and worker-backed large recalculation remain planned.
- Macro sandboxing runs off the main thread and does not expose the application API except through capabilities, but browser workers still have their native globals. Production deployment must pair this with CSP and a stricter execution origin before untrusted macros are enabled.
- Clipboard rich-format support currently preserves values and formulas as text. Full Excel border, merge, style, and internal rich object transfer remains planned.
- Search and replace currently operate on materialized cell raw values. Full Excel find options such as display-value search, formatting search, comments, formulas-vs-values modes, workbook-scoped replace previews, and regex/wildcard variants remain planned.
- Row/column layout controls currently apply through the ribbon, side panel, cell context menu, SVG row/column header context menus, selective adjacent unhide commands, and direct SVG header drag resizing. Grouped outline controls remain planned.
- Row/column insert and delete controls do not yet rewrite formula references, defined names, structured references, or full conditional-format/data-validation ranges with Excel-compatible semantics.
- Selection supports cells, keyboard-extended ranges, row headers, column headers, and all-cells selection. Multiple disjoint ranges, drag selection handles, whole-row/whole-column copy optimization, and name-box range entry remain planned.
- Freeze controls currently support Excel-style freeze panes at the active cell, freeze-top-row, freeze-first-column, and unfreeze panes. Split panes and per-sheet view presets remain planned.
- Page Layout currently edits representative print setup attributes only. Print preview, page breaks, repeating print titles, headers/footers, scaling, and full Excel page setup dialogs remain planned.
- Sort and filter controls currently cover active-column contains filtering and used-range value sorting with the first used row treated as a header. Full Excel filter criteria menus, multi-column sort keys, sort-on-format/icon/color, and filtered-range-only sort semantics remain planned.
- Local font raw byte access is intentionally not exposed to macros. Font metrics are not yet used for full Excel-compatible line breaking or print preview.
- Performance profiling, broader keyboard/file/compatibility E2E suites, security fuzzing, and Excel golden compatibility suites are planned.

## Security defaults

- The app does not upload workbooks by default.
- Macros require a manifest and explicit execution.
- TypeScript macro execution fails closed if the Oxc WASM transform is unavailable.
- CSV export prefixes formula-like text values to reduce spreadsheet formula injection risk.
