import { describe, expect, it } from "vitest";
import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS, isFormulaError } from "../src/model/types";
import { createWorkbook, createWorksheet, getWorksheet, upsertCellRecord } from "../src/model/workbook";
import { WorkbookStore } from "../src/store/workbookStore";

describe("WorkbookStore", () => {
  it("keeps Excel limits logical and materializes sparse cells only", () => {
    const store = new WorkbookStore(createWorkbook());
    const snapshot = store.getSnapshot();
    expect(snapshot.maxRows).toBe(EXCEL_MAX_ROWS);
    expect(snapshot.maxCols).toBe(EXCEL_MAX_COLS);
    expect(snapshot.diagnostics.materializedCells).toBeLessThan(100);
  });

  it("caches snapshots between store changes for useSyncExternalStore", () => {
    const store = new WorkbookStore(createWorkbook());
    const first = store.getSnapshot();
    expect(store.getSnapshot()).toBe(first);

    const sheetId = store.getWorkbook().activeSheetId;
    store.setCellRaw({ sheetId, row: 9, col: 1 }, "changed");
    expect(store.getSnapshot()).not.toBe(first);
  });

  it("preserves cached values for unsupported formulas loaded from files", () => {
    const workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;
    upsertCellRecord(workbook, { sheetId, row: 6, col: 6 }, "=テスト()", 123, 1);
    const store = new WorkbookStore(createWorkbook());

    expect(() => store.replaceWorkbook(workbook)).not.toThrow();
    expect(store.getCellRaw({ sheetId, row: 6, col: 6 })).toBe("=テスト()");
    expect(store.getCellValue({ sheetId, row: 6, col: 6 })).toBe(123);
  });

  it("reflects sheet layout metadata in visible SVG snapshots", () => {
    const workbook = createWorkbook();
    const sheet = getWorksheet(workbook);
    sheet.rowMetadata.set(2, { height: 40 });
    sheet.rowMetadata.set(3, { hidden: true });
    sheet.hiddenRows.add(3);
    sheet.columnMetadata.set(2, { width: 140 });
    sheet.columnMetadata.set(3, { hidden: true });
    sheet.hiddenColumns.add(3);
    sheet.mergedCells.push({ sheetId: sheet.id, startRow: 1, startCol: 1, endRow: 2, endCol: 2 });
    sheet.panes = { frozenRows: 2, frozenCols: 1 };

    const store = new WorkbookStore(workbook);
    const snapshot = store.getSnapshot();
    const merged = snapshot.visibleCells.find((cell) => cell.a1 === "A1");

    expect(snapshot.rowHeaders.find((row) => row.row === 2)?.height).toBe(40);
    expect(snapshot.rowHeaders.some((row) => row.row === 3)).toBe(false);
    expect(snapshot.columnHeaders.find((column) => column.col === 2)?.width).toBe(140);
    expect(snapshot.columnHeaders.some((column) => column.col === 3)).toBe(false);
    expect(merged?.merged).toBe(true);
    expect(merged?.width).toBe(236);
    expect(merged?.height).toBe(64);
    expect(snapshot.freezePane).toEqual({ frozenRows: 2, frozenCols: 1, x: 144, y: 92 });
  });

  it("freezes the top row and first column through view shortcuts", () => {
    const store = new WorkbookStore(createWorkbook());

    store.freezeTopRow();
    expect(store.getSnapshot().freezePane).toEqual({ frozenRows: 1, frozenCols: 0, x: 48, y: 52 });
    expect(store.getSnapshot().statusText).toBe("Frozen top row");

    store.freezeFirstColumn();
    expect(store.getSnapshot().freezePane).toEqual({ frozenRows: 0, frozenCols: 1, x: 144, y: 28 });
    expect(store.getSnapshot().statusText).toBe("Frozen first column");
  });

  it("resizes explicit rows and columns without changing the active cell", () => {
    const store = new WorkbookStore(createWorkbook());

    store.setColumnWidth(3, 132);
    store.setRowHeight(4, 46);

    const snapshot = store.getSnapshot();
    expect(snapshot.selection.active).toMatchObject({ row: 1, col: 1 });
    expect(snapshot.columnHeaders.find((column) => column.col === 3)?.width).toBe(132);
    expect(snapshot.rowHeaders.find((row) => row.row === 4)?.height).toBe(46);
    expect(snapshot.statusText).toBe("Set row 4 height to 46px");
  });

  it("unhides hidden rows and columns adjacent to the active header", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheet = getWorksheet(store.getWorkbook());

    store.selectColumn(2);
    store.hideActiveColumn();
    expect(sheet.hiddenColumns.has(2)).toBe(true);
    expect(store.getSnapshot().selection.active.col).toBe(3);

    store.unhideHiddenColumnsNearActive();
    expect(sheet.hiddenColumns.has(2)).toBe(false);
    expect(sheet.columnMetadata.get(2)?.hidden).toBe(false);
    expect(store.getSnapshot().statusText).toBe("Unhid column B");

    store.selectRow(2);
    store.hideActiveRow();
    expect(sheet.hiddenRows.has(2)).toBe(true);
    expect(store.getSnapshot().selection.active.row).toBe(3);

    store.unhideHiddenRowsNearActive();
    expect(sheet.hiddenRows.has(2)).toBe(false);
    expect(sheet.rowMetadata.get(2)?.hidden).toBe(false);
    expect(store.getSnapshot().statusText).toBe("Unhid row 2");
  });

  it("merges the selection and centers the merge anchor", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheet = getWorksheet(store.getWorkbook());

    store.selectCell({ sheetId: sheet.id, row: 1, col: 2 });
    store.setActiveRaw("Merged header");
    store.moveSelection(0, 1, true);
    store.mergeSelectionCenter();

    const snapshot = store.getSnapshot();
    const merged = snapshot.visibleCells.find((cell) => cell.a1 === "B1");

    expect(sheet.mergedCells).toEqual([{ sheetId: sheet.id, startRow: 1, startCol: 2, endRow: 1, endCol: 3 }]);
    expect(merged?.merged).toBe(true);
    expect(merged?.width).toBe(192);
    expect(merged?.style?.horizontalAlign).toBe("center");
    expect(merged?.style?.verticalAlign).toBe("middle");

    store.unmergeActiveCell();
    expect(sheet.mergedCells).toEqual([]);
  });

  it("updates active-sheet page setup settings", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheet = getWorksheet(store.getWorkbook());

    store.setActiveSheetPageOrientation("landscape");
    store.setActiveSheetPaperSize("a4");
    store.setActiveSheetMarginsPreset("narrow");
    store.setActiveSheetPrintGridLines(true);

    expect(store.getSnapshot().pageSetup).toEqual({
      orientation: "landscape",
      paperSize: "a4",
      margins: "narrow",
      printGridLines: true,
    });
    expect(sheet.pageSetup).toEqual({
      printOptions: { gridLines: "1" },
      pageMargins: { left: "0.25", right: "0.25", top: "0.75", bottom: "0.75", header: "0.3", footer: "0.3" },
      pageSetup: { orientation: "landscape", paperSize: "9" },
    });
  });

  it("enforces decimal data validation set through the active cell", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheet = getWorksheet(store.getWorkbook());
    store.selectCell({ sheetId: sheet.id, row: 4, col: 4 });

    store.setActiveCellNumberBetweenValidation("decimal", 0, 1);

    expect(store.getSnapshot().activeDataValidation).toEqual({
      type: "decimal",
      operator: "between",
      minimum: 0,
      maximum: 1,
      formula1: "0",
      formula2: "1",
    });

    store.setActiveRaw("0.5");
    expect(store.getSnapshot().formulaText).toBe("0.5");

    store.setActiveRaw("2");
    expect(store.getSnapshot().formulaText).toBe("0.5");
    expect(store.getSnapshot().statusText).toBe("Invalid value for D4. Enter a decimal between 0 and 1");
  });

  it("stores active-cell comments and exposes SVG comment indicators", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;
    store.selectCell({ sheetId, row: 4, col: 4 });

    store.setActiveComment("Check this assumption", "Analyst");
    const snapshot = store.getSnapshot();
    const cell = snapshot.visibleCells.find((visible) => visible.a1 === "D4");

    expect(snapshot.activeComment?.text).toBe("Check this assumption");
    expect(snapshot.activeComment?.author).toBe("Analyst");
    expect(snapshot.diagnostics.comments).toBe(1);
    expect(cell?.comment?.text).toBe("Check this assumption");

    store.clearActiveComment();
    expect(store.getSnapshot().activeComment).toBeUndefined();
    expect(store.getSnapshot().diagnostics.comments).toBe(0);
  });

  it("propagates dirty signal dependencies after edits", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;
    store.setCellRaw({ sheetId, row: 10, col: 1 }, "2");
    store.setCellRaw({ sheetId, row: 11, col: 1 }, "3");
    store.setCellRaw({ sheetId, row: 12, col: 1 }, "=SUM(A10:A11)");

    expect(store.getCellValue({ sheetId, row: 12, col: 1 })).toBe(5);

    store.setCellRaw({ sheetId, row: 10, col: 1 }, "10");
    expect(store.getCellValue({ sheetId, row: 12, col: 1 })).toBe(13);
  });

  it("recalculates sheet-qualified and defined-name references", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Second Sheet"));
    workbook.definedNames.set("TaxRate", { sheetId: "sheet-1", startRow: 10, startCol: 1, endRow: 10, endCol: 1 });
    const store = new WorkbookStore(workbook);

    store.setCellRaw({ sheetId: "sheet-2", row: 1, col: 2 }, "7");
    store.setCellRaw({ sheetId: "sheet-1", row: 10, col: 1 }, "0.08");
    store.setCellRaw({ sheetId: "sheet-1", row: 10, col: 2 }, "='Second Sheet'!B1*2");
    store.setCellRaw({ sheetId: "sheet-1", row: 10, col: 3 }, "=TaxRate*100");

    expect(store.getCellValue({ sheetId: "sheet-1", row: 10, col: 2 })).toBe(14);
    expect(store.getCellValue({ sheetId: "sheet-1", row: 10, col: 3 })).toBe(8);

    store.setCellRaw({ sheetId: "sheet-2", row: 1, col: 2 }, "9");
    store.setCellRaw({ sheetId: "sheet-1", row: 10, col: 1 }, "0.1");

    expect(store.getCellValue({ sheetId: "sheet-1", row: 10, col: 2 })).toBe(18);
    expect(store.getCellValue({ sheetId: "sheet-1", row: 10, col: 3 })).toBe(10);
  });

  it("switches active worksheets and exposes sheet tab snapshots", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Operations"));
    const store = new WorkbookStore(workbook);

    store.setCellRaw({ sheetId: "sheet-2", row: 1, col: 1 }, "Ops value");
    store.switchSheet("sheet-2");

    let snapshot = store.getSnapshot();
    expect(snapshot.activeSheetId).toBe("sheet-2");
    expect(snapshot.activeSheetName).toBe("Operations");
    expect(snapshot.formulaText).toBe("Ops value");
    expect(snapshot.sheets).toEqual([
      { id: "sheet-1", name: "Sheet1", active: false },
      { id: "sheet-2", name: "Operations", active: true },
    ]);
    expect(snapshot.visibleCells.find((cell) => cell.a1 === "A1")?.text).toBe("Ops value");

    store.switchSheet("sheet-1");
    snapshot = store.getSnapshot();
    expect(snapshot.activeSheetName).toBe("Sheet1");
    expect(snapshot.formulaText).toBe("1200");
  });

  it("recalculates formulas that use R1C1 references", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 89, col: 2 }, "2");
    store.setCellRaw({ sheetId, row: 90, col: 1 }, "3");
    store.setCellRaw({ sheetId, row: 90, col: 2 }, "=R[-1]C+RC[-1]");

    expect(store.getCellValue({ sheetId, row: 90, col: 2 })).toBe(5);

    store.setCellRaw({ sheetId, row: 89, col: 2 }, "8");

    expect(store.getCellValue({ sheetId, row: 90, col: 2 })).toBe(11);
  });

  it("evaluates comparison operators and IF formulas through dependency recalculation", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 91, col: 1 }, "10");
    store.setCellRaw({ sheetId, row: 91, col: 2 }, '=IF(A91>=10,"ok","low")');
    store.setCellRaw({ sheetId, row: 91, col: 3 }, "=A91<>10");

    expect(store.getCellValue({ sheetId, row: 91, col: 2 })).toBe("ok");
    expect(store.getCellValue({ sheetId, row: 91, col: 3 })).toBe(false);

    store.setCellRaw({ sheetId, row: 91, col: 1 }, "9");

    expect(store.getCellValue({ sheetId, row: 91, col: 2 })).toBe("low");
    expect(store.getCellValue({ sheetId, row: 91, col: 3 })).toBe(true);
  });

  it("evaluates logical aggregate functions through dependency recalculation", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 92, col: 1 }, "10");
    store.setCellRaw({ sheetId, row: 92, col: 2 }, "5");
    store.setCellRaw({ sheetId, row: 92, col: 3 }, "=AND(A92>9,B92<6)");
    store.setCellRaw({ sheetId, row: 92, col: 4 }, "=OR(A92<5,NOT(B92=0))");

    expect(store.getCellValue({ sheetId, row: 92, col: 3 })).toBe(true);
    expect(store.getCellValue({ sheetId, row: 92, col: 4 })).toBe(true);

    store.setCellRaw({ sheetId, row: 92, col: 2 }, "7");

    expect(store.getCellValue({ sheetId, row: 92, col: 3 })).toBe(false);
    expect(store.getCellValue({ sheetId, row: 92, col: 4 })).toBe(true);
  });

  it("uses sheet-scoped defined names for dependency recalculation", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Scoped"));
    workbook.definedNames.set("Input", { sheetId: "sheet-1", startRow: 80, startCol: 1, endRow: 80, endCol: 1 });
    workbook.sheetDefinedNames.set("sheet-2", new Map([["Input", { sheetId: "sheet-2", startRow: 80, startCol: 1, endRow: 80, endCol: 1 }]]));
    const store = new WorkbookStore(workbook);

    store.setCellRaw({ sheetId: "sheet-1", row: 80, col: 1 }, "3");
    store.setCellRaw({ sheetId: "sheet-2", row: 80, col: 1 }, "5");
    store.setCellRaw({ sheetId: "sheet-1", row: 80, col: 2 }, "=Input*2");
    store.setCellRaw({ sheetId: "sheet-2", row: 80, col: 2 }, "=Input*2");

    expect(store.getCellValue({ sheetId: "sheet-1", row: 80, col: 2 })).toBe(6);
    expect(store.getCellValue({ sheetId: "sheet-2", row: 80, col: 2 })).toBe(10);

    store.setCellRaw({ sheetId: "sheet-2", row: 80, col: 1 }, "7");

    expect(store.getCellValue({ sheetId: "sheet-1", row: 80, col: 2 })).toBe(6);
    expect(store.getCellValue({ sheetId: "sheet-2", row: 80, col: 2 })).toBe(14);
  });

  it("defers dependent recalculation in manual calculation mode", () => {
    const workbook = createWorkbook();
    workbook.calculationSettings.mode = "manual";
    const store = new WorkbookStore(workbook);
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 70, col: 1 }, "2");
    store.setCellRaw({ sheetId, row: 70, col: 2 }, "=A70*2");
    expect(store.getCellValue({ sheetId, row: 70, col: 2 })).toBe(4);

    store.setCellRaw({ sheetId, row: 70, col: 1 }, "5");

    expect(store.getCellValue({ sheetId, row: 70, col: 2 })).toBe(4);
    expect(store.getSnapshot().diagnostics.dirtyCells).toBeGreaterThan(0);

    store.recalculateAll();
    expect(store.getCellValue({ sheetId, row: 70, col: 2 })).toBe(10);
    expect(store.getSnapshot().diagnostics.dirtyCells).toBe(0);
  });

  it("switches calculation mode and recalculates dirty formulas when returning to automatic", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 71, col: 1 }, "2");
    store.setCellRaw({ sheetId, row: 71, col: 2 }, "=A71*2");
    expect(store.getCellValue({ sheetId, row: 71, col: 2 })).toBe(4);

    store.setCalculationMode("manual");
    store.setCellRaw({ sheetId, row: 71, col: 1 }, "8");
    expect(store.getCellValue({ sheetId, row: 71, col: 2 })).toBe(4);
    expect(store.getSnapshot().calculation.mode).toBe("manual");
    expect(store.getSnapshot().diagnostics.dirtyCells).toBeGreaterThan(0);

    store.setCalculationMode("automatic");
    expect(store.getCellValue({ sheetId, row: 71, col: 2 })).toBe(16);
    expect(store.getSnapshot().calculation.mode).toBe("automatic");
    expect(store.getSnapshot().diagnostics.dirtyCells).toBe(0);
  });

  it("materializes dynamic array spill cells and reports the real spill range", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 10, col: 5 }, "=SEQUENCE(2,3)");

    expect(store.getCellRaw({ sheetId, row: 10, col: 5 })).toBe("=SEQUENCE(2,3)");
    expect(store.getCellValue({ sheetId, row: 10, col: 5 })).toEqual([
      [1, 2, 3],
      [4, 5, 6],
    ]);
    expect(store.getCellValue({ sheetId, row: 11, col: 7 })).toBe(6);

    store.selectCell({ sheetId, row: 10, col: 5 });
    const anchor = store.getSnapshot().visibleCells.find((cell) => cell.a1 === "E10");
    expect(anchor?.spillRange).toEqual({ sheetId, startRow: 10, startCol: 5, endRow: 11, endCol: 7 });
  });

  it("returns #SPILL! when a dynamic array target range is blocked", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 20, col: 2 }, "blocked");
    store.setCellRaw({ sheetId, row: 20, col: 1 }, "=SEQUENCE(1,2)");

    const value = store.getCellValue({ sheetId, row: 20, col: 1 });
    expect(isFormulaError(value)).toBe(true);
    expect(isFormulaError(value) ? value.code : "").toBe("#SPILL!");
    expect(store.getCellRaw({ sheetId, row: 20, col: 2 })).toBe("blocked");
  });

  it("clears old spill children when a dynamic array formula changes shape", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 30, col: 1 }, "=SEQUENCE(2,2)");
    expect(store.getCellValue({ sheetId, row: 31, col: 2 })).toBe(4);

    store.setCellRaw({ sheetId, row: 30, col: 1 }, "=SEQUENCE(1,1)");
    expect(store.getCellValue({ sheetId, row: 30, col: 1 })).toEqual([[1]]);
    expect(store.getCellRaw({ sheetId, row: 31, col: 2 })).toBe("");
    expect(store.getCellValue({ sheetId, row: 31, col: 2 })).toBe(null);
  });

  it("spills literal array constants", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 40, col: 1 }, '={1,2;"A","B"}');

    expect(store.getCellValue({ sheetId, row: 40, col: 1 })).toEqual([
      [1, 2],
      ["A", "B"],
    ]);
    expect(store.getCellValue({ sheetId, row: 40, col: 2 })).toBe(2);
    expect(store.getCellValue({ sheetId, row: 41, col: 1 })).toBe("A");
    expect(store.getCellValue({ sheetId, row: 41, col: 2 })).toBe("B");
  });

  it("passes array constants into dynamic array functions", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.setCellRaw({ sheetId, row: 50, col: 1 }, "=TRANSPOSE({1,2;3,4})");

    expect(store.getCellValue({ sheetId, row: 50, col: 1 })).toEqual([
      [1, 3],
      [2, 4],
    ]);
    expect(store.getCellValue({ sheetId, row: 50, col: 2 })).toBe(3);
    expect(store.getCellValue({ sheetId, row: 51, col: 1 })).toBe(2);
    expect(store.getCellValue({ sheetId, row: 51, col: 2 })).toBe(4);
  });

  it("prefixes formula-like CSV text values", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;
    store.setCellRaw({ sheetId, row: 8, col: 1 }, "+cmd");
    expect(store.exportCsv(",")).toContain("'+cmd");
  });

  it("undoes and redoes a multi-cell paste as one command", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;
    store.selectCell({ sheetId, row: 20, col: 1 });

    store.pasteMatrix([
      ["A", "B"],
      ["C", "D"],
    ]);

    expect(store.getCellRaw({ sheetId, row: 20, col: 1 })).toBe("A");
    expect(store.getCellRaw({ sheetId, row: 21, col: 2 })).toBe("D");
    expect(store.getSnapshot().history.undoLabel).toBe("Paste");

    store.undo();
    expect(store.getCellRaw({ sheetId, row: 20, col: 1 })).toBe("");
    expect(store.getCellRaw({ sheetId, row: 21, col: 2 })).toBe("");
    expect(store.getSnapshot().history.redoLabel).toBe("Paste");

    store.redo();
    expect(store.getCellRaw({ sheetId, row: 20, col: 1 })).toBe("A");
    expect(store.getCellRaw({ sheetId, row: 21, col: 2 })).toBe("D");
  });

  it("groups macro writes into one undoable history batch", () => {
    const store = new WorkbookStore(createWorkbook());
    const sheetId = store.getWorkbook().activeSheetId;

    store.beginHistoryBatch("Macro: Fill labels", "macro");
    store.setCellRaw({ sheetId, row: 30, col: 1 }, "one", "macro");
    store.setCellRaw({ sheetId, row: 30, col: 2 }, "two", "macro");
    store.endHistoryBatch();

    expect(store.getSnapshot().history.undoLabel).toBe("Macro: Fill labels");
    store.undo();
    expect(store.getCellRaw({ sheetId, row: 30, col: 1 })).toBe("");
    expect(store.getCellRaw({ sheetId, row: 30, col: 2 })).toBe("");
  });
});
