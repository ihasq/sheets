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
- SpreadsheetML stylesheet preservation and per-cell `s` style-index import/export, including styled blank cells.
- SpreadsheetML worksheet `autoFilter` range import/export.
- SpreadsheetML conditional-formatting block import/export, preserving `sqref`, attributes, and child rule XML.
- SpreadsheetML worksheet data-validation rule import/export, preserving `sqref`, attributes, and `formula1`/`formula2` bodies.
- SpreadsheetML workbook and sheet protection metadata import/export for `workbookProtection` and `sheetProtection` attributes.
- Unsupported Open XML part preservation for non-regenerated ZIP parts, plus content-type and workbook/package relationship carry-forward for preserved parts such as `vbaProject.bin`.
- SpreadsheetML row height, column width, hidden rows/columns, merged-cell ranges, and frozen pane metadata import/export.
- SVG viewport layout now reflects row height, column width, hidden rows/columns, merged-cell spans, and model-defined freeze pane lines.
- SVG spill-range display now uses the formula anchor's actual materialized spill range.
- Cell notes/comments with active-cell editing, diagnostics count, SVG corner indicators, and SpreadsheetML comment-part import/export.
- Local Font Access API permission-gated metadata enumeration.
- Macro execution boundary using a dedicated module worker, capability-shaped workbook API, timeout termination, manifest checks, and a fixed `oxc-wasm` import contract for TypeScript transforms.
- Keyboard navigation for arrows, Shift+arrows, Ctrl/Cmd+arrows, Enter, Tab, F2, Delete/Backspace, Ctrl/Cmd+Z, and Ctrl/Cmd+Y.
- Clipboard copy/cut/paste for plain text, TSV, and sanitized HTML tables, including internal HTML serialization for selected ranges.
- Command-unit undo/redo for direct edits, paste/clear operations, and macro write batches.
- Puppeteer smoke E2E for SVG grid rendering, formula-bar edits with dependent recalculation, R1C1 formula entry, IF/comparison and AND/NOT formula entry, and comment indicator updates.
- Documentation of unsupported or partial areas.

## Partial or planned

- The Open XML layer currently handles core workbook/sheet/shared-string/cell value and formula parts, workbook-level and sheet-scoped defined names, basic table metadata parts, stylesheet/style-index preservation, selected sheet layout metadata, worksheet auto-filter ranges, conditional-formatting rule XML, worksheet data-validation rules, workbook/sheet protection metadata, note comment XML parts, and preserves unsupported ZIP parts where possible. It does not yet semantically edit style records, table UI/structured references, conditional-formatting UI/rendering, filter criteria, data-validation UI/enforcement, protection UI/enforcement, drawing anchors, charts, threaded comments, or VBA projects.
- Cell comments currently round-trip plain note text and authors through SpreadsheetML comment parts. VML note shape anchors, rich comment formatting, and threaded comment import/export remain planned.
- Formula parsing supports common A1 references, absolute references, absolute/relative R1C1 references, sheet-qualified references, workbook and sheet-scoped defined names, ranges, arithmetic, comparisons, string literals, array constants, function calls, and a small logical/dynamic-array function subset. Unsupported formulas can remain loaded with cached values, but full Excel grammar, structured references, 3D references, localized formula names, legacy array formulas, and iterative circular calculation evaluation remain planned.
- Macro sandboxing runs off the main thread and does not expose the application API except through capabilities, but browser workers still have their native globals. Production deployment must pair this with CSP and a stricter execution origin before untrusted macros are enabled.
- Clipboard rich-format support currently preserves values and formulas as text. Full Excel border, merge, style, and internal rich object transfer remains planned.
- Local font raw byte access is intentionally not exposed to macros. Font metrics are not yet used for full Excel-compatible line breaking or print preview.
- Performance profiling, broader keyboard/file/compatibility E2E suites, security fuzzing, and Excel golden compatibility suites are planned.

## Security defaults

- The app does not upload workbooks by default.
- Macros require a manifest and explicit execution.
- TypeScript macro execution fails closed if the Oxc WASM transform is unavailable.
- CSV export prefixes formula-like text values to reduce spreadsheet formula injection risk.
