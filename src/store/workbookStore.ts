import { evaluateFormulaAst } from "../formula/evaluator";
import { parseFormula } from "../formula/parser";
import { cellKey, localCellKey, toA1 } from "../model/addresses";
import {
  type CellRange,
  type CellComment,
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  excelError,
  scalarToDisplay,
  type CalculationContext,
  type CalculationResult,
  type CellAddress,
  type CellListener,
  type CellSignal,
  type CellValue,
  type DirtyReason,
  type FormulaScalar,
  type FormulaArray,
  type FormulaValue,
  type WorkbookModel,
  type WorkbookTransaction,
} from "../model/types";
import { createWorkbook, getCellRecord, getWorksheet, upsertCellRecord } from "../model/workbook";

export type SelectionState = {
  active: CellAddress;
  anchor: CellAddress;
  focusMode: "grid" | "formula" | "editor";
};

export type ViewportState = {
  row: number;
  col: number;
  width: number;
  height: number;
  zoom: number;
};

export type VisibleCellSnapshot = {
  address: CellAddress;
  a1: string;
  text: string;
  raw: string;
  x: number;
  y: number;
  width: number;
  height: number;
  selected: boolean;
  active: boolean;
  merged: boolean;
  mergeAnchor: boolean;
  comment?: CellComment;
  spillRange?: CellRange;
  spillWidth?: number;
  spillHeight?: number;
  formula?: string;
};

export type CellEdit = {
  address: CellAddress;
  raw: string;
};

export type HistoryEntry = {
  id: string;
  label: string;
  source: WorkbookTransaction["source"];
  timestamp: number;
  edits: {
    address: CellAddress;
    beforeRaw: string;
    afterRaw: string;
  }[];
};

export type WorkbookSnapshot = {
  version: number;
  workbookName: string;
  fileHandleName?: string;
  activeSheetId: string;
  activeSheetName: string;
  sheets: { id: string; name: string; active: boolean }[];
  maxRows: number;
  maxCols: number;
  selection: SelectionState;
  viewport: ViewportState;
  visibleCells: VisibleCellSnapshot[];
  rowHeaders: { row: number; y: number; height: number; selected: boolean }[];
  columnHeaders: { col: number; label: string; x: number; width: number; selected: boolean }[];
  freezePane: {
    frozenRows: number;
    frozenCols: number;
    x: number;
    y: number;
  };
  formulaText: string;
  activeComment?: CellComment;
  statusText: string;
  history: {
    canUndo: boolean;
    canRedo: boolean;
    undoLabel?: string;
    redoLabel?: string;
  };
  diagnostics: {
    materializedCells: number;
    dirtyCells: number;
    dependencyEdges: number;
    comments: number;
  };
};

const DEFAULT_ROW_HEIGHT = 24;
const DEFAULT_COL_WIDTH = 96;
const HEADER_WIDTH = 48;
const HEADER_HEIGHT = 28;
const BUFFER_ROWS = 6;
const BUFFER_COLS = 4;

class CellSignalImpl implements CellSignal<FormulaValue> {
  private value: FormulaValue = null;
  private raw = "";
  private formulaAst: ReturnType<typeof parseFormula> | null = null;
  private dependencySet = new Map<string, CellAddress>();
  private dependentSet = new Map<string, CellAddress>();
  private listeners = new Set<CellListener>();
  private dirtyReasons = new Set<DirtyReason>();
  private volatile = false;
  version = 0;

  constructor(readonly address: CellAddress) {}

  get(): FormulaValue {
    return this.value;
  }

  getRaw(): string {
    return this.raw;
  }

  getFormula(): string | undefined {
    return this.raw.startsWith("=") ? this.raw.slice(1) : undefined;
  }

  isDirty(): boolean {
    return this.dirtyReasons.size > 0;
  }

  isVolatile(): boolean {
    return this.volatile;
  }

  set(value: FormulaValue, _tx: WorkbookTransaction): void {
    this.value = value;
    this.version += 1;
    this.notify();
  }

  setRaw(raw: string, value: FormulaValue, parsed: ReturnType<typeof parseFormula> | null): void {
    this.raw = raw;
    this.value = value;
    this.formulaAst = parsed;
    this.volatile = parsed?.volatile ?? false;
    this.dependencySet = new Map((parsed?.dependencies ?? []).map((address) => [cellKey(address), address]));
    this.version += 1;
    this.dirtyReasons.clear();
    this.notify();
  }

  setDependencies(dependencies: CellAddress[]): void {
    this.dependencySet = new Map(dependencies.map((address) => [cellKey(address), address]));
  }

  addDependent(address: CellAddress): void {
    this.dependentSet.set(cellKey(address), address);
  }

  removeDependent(address: CellAddress): void {
    this.dependentSet.delete(cellKey(address));
  }

  subscribe(listener: CellListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  dependencies(): Iterable<CellAddress> {
    return this.dependencySet.values();
  }

  dependents(): Iterable<CellAddress> {
    return this.dependentSet.values();
  }

  markDirty(reason: DirtyReason): void {
    this.dirtyReasons.add(reason);
  }

  recompute(ctx: CalculationContext): CalculationResult {
    if (!this.formulaAst) {
      this.dirtyReasons.clear();
      return {
        value: this.value,
        dependencies: [...this.dependencySet.values()],
        volatile: this.volatile,
      };
    }
    try {
      const value = evaluateFormulaAst(this.formulaAst.ast, this.address.sheetId, { ...ctx, formulaAddress: this.address });
      this.value = value;
      this.version += 1;
      this.dirtyReasons.clear();
      this.notify();
      return {
        value,
        dependencies: [...this.dependencySet.values()],
        volatile: this.volatile,
        error: value && typeof value === "object" && !Array.isArray(value) && "kind" in value ? value : undefined,
      };
    } catch (error) {
      const formulaError = excelError("#CALC!", error instanceof Error ? error.message : "Formula evaluation failed");
      this.value = formulaError;
      this.version += 1;
      this.dirtyReasons.clear();
      this.notify();
      return {
        value: formulaError,
        dependencies: [...this.dependencySet.values()],
        volatile: this.volatile,
        error: formulaError,
      };
    }
  }

  private notify(): void {
    for (const listener of this.listeners) {
      listener(this.address);
    }
  }
}

export class WorkbookStore {
  private workbook: WorkbookModel;
  private readonly signals = new Map<string, CellSignalImpl>();
  private readonly subscribers = new Set<() => void>();
  private version = 0;
  private snapshotCache: WorkbookSnapshot | null = null;
  private statusText = "Ready";
  private fileHandle: unknown;
  private readonly undoStack: HistoryEntry[] = [];
  private readonly redoStack: HistoryEntry[] = [];
  private activeHistoryBatch: {
    label: string;
    source: WorkbookTransaction["source"];
    edits: Map<string, HistoryEntry["edits"][number]>;
  } | null = null;
  private selection: SelectionState;
  private viewport: ViewportState = {
    row: 1,
    col: 1,
    width: 960,
    height: 560,
    zoom: 1,
  };

  constructor(workbook = createWorkbook()) {
    this.workbook = workbook;
    this.selection = {
      active: { sheetId: workbook.activeSheetId, row: 1, col: 1 },
      anchor: { sheetId: workbook.activeSheetId, row: 1, col: 1 },
      focusMode: "grid",
    };
    this.seedInitialWorkbook();
  }

  subscribe = (listener: () => void): (() => void) => {
    this.subscribers.add(listener);
    return () => this.subscribers.delete(listener);
  };

  getWorkbook(): WorkbookModel {
    return this.workbook;
  }

  replaceWorkbook(workbook: WorkbookModel, fileHandle?: unknown): void {
    this.workbook = workbook;
    this.fileHandle = fileHandle;
    this.signals.clear();
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.activeHistoryBatch = null;
    for (const sheet of workbook.worksheets) {
      for (const record of sheet.cells.values()) {
        const signal = this.ensureSignal(record.address);
        let parsed: ReturnType<typeof parseFormula> | null = null;
        if (record.raw.startsWith("=")) {
          try {
            parsed = parseFormula(record.raw, record.address.sheetId, this.workbook, record.address);
          } catch {
            parsed = null;
          }
        }
        signal.setRaw(record.raw, record.value, parsed);
      }
    }
    this.rebuildDependencyEdges();
    this.selection = {
      active: { sheetId: workbook.activeSheetId, row: 1, col: 1 },
      anchor: { sheetId: workbook.activeSheetId, row: 1, col: 1 },
      focusMode: "grid",
    };
    this.statusText = `Opened ${workbook.metadata.name}`;
    this.bump();
  }

  getFileHandle<T>(): T | undefined {
    return this.fileHandle as T | undefined;
  }

  setFileHandle(handle: unknown, name?: string): void {
    this.fileHandle = handle;
    if (name) {
      this.workbook.fileHandleName = name;
    }
    this.bump();
  }

  setStatus(text: string): void {
    this.statusText = text;
    this.bump();
  }

  getSnapshot = (): WorkbookSnapshot => {
    if (this.snapshotCache?.version === this.version) {
      return this.snapshotCache;
    }

    const sheet = getWorksheet(this.workbook);
    const zoom = this.viewport.zoom;
    const rowStart = Math.max(1, this.viewport.row);
    const colStart = Math.max(1, this.viewport.col);
    const visibleCells: VisibleCellSnapshot[] = [];
    const rowHeaders: WorkbookSnapshot["rowHeaders"] = [];
    const columnHeaders: WorkbookSnapshot["columnHeaders"] = [];
    const activeKey = localCellKey(this.selection.active.row, this.selection.active.col);
    const minSelectedRow = Math.min(this.selection.active.row, this.selection.anchor.row);
    const maxSelectedRow = Math.max(this.selection.active.row, this.selection.anchor.row);
    const minSelectedCol = Math.min(this.selection.active.col, this.selection.anchor.col);
    const maxSelectedCol = Math.max(this.selection.active.col, this.selection.anchor.col);
    const visibleRows = buildVisibleRows(sheet, rowStart, this.viewport.height, zoom);
    const visibleColumns = buildVisibleColumns(sheet, colStart, this.viewport.width, zoom);
    const visibleRowsByNumber = new Map(visibleRows.map((row) => [row.row, row]));
    const visibleColumnsByNumber = new Map(visibleColumns.map((column) => [column.col, column]));
    const merges = buildMergeLookup(sheet.mergedCells);
    const comments = buildCommentLookup(sheet.comments);

    for (const column of visibleColumns) {
      columnHeaders.push({
        col: column.col,
        label: toA1({ row: 1, col: column.col }).replace("1", ""),
        x: column.x,
        width: column.width,
        selected: column.col >= minSelectedCol && column.col <= maxSelectedCol,
      });
    }

    for (const rowLayout of visibleRows) {
      rowHeaders.push({
        row: rowLayout.row,
        y: rowLayout.y,
        height: rowLayout.height,
        selected: rowLayout.row >= minSelectedRow && rowLayout.row <= maxSelectedRow,
      });
      for (const columnLayout of visibleColumns) {
        const mergeRange = merges.byCell.get(localCellKey(rowLayout.row, columnLayout.col));
        const mergeAnchor = Boolean(mergeRange && mergeRange.startRow === rowLayout.row && mergeRange.startCol === columnLayout.col);
        if (mergeRange && !mergeAnchor) {
          continue;
        }
        const row = rowLayout.row;
        const col = columnLayout.col;
        const record = sheet.cells.get(localCellKey(row, col));
        const comment = comments.get(localCellKey(row, col));
        const raw = record?.raw ?? "";
        const value = record?.value ?? null;
        const selected = row >= minSelectedRow && row <= maxSelectedRow && col >= minSelectedCol && col <= maxSelectedCol;
        const span = mergeRange ? mergedCellSize(mergeRange, visibleRowsByNumber, visibleColumnsByNumber, rowLayout, columnLayout) : null;
        const spillSpan = record?.spillRange
          ? mergedCellSize(record.spillRange, visibleRowsByNumber, visibleColumnsByNumber, rowLayout, columnLayout)
          : null;
        visibleCells.push({
          address: { sheetId: sheet.id, row, col },
          a1: toA1({ row, col }),
          text: scalarToDisplay(value),
          raw,
          formula: record?.formula,
          x: columnLayout.x,
          y: rowLayout.y,
          width: span?.width ?? columnLayout.width,
          height: span?.height ?? rowLayout.height,
          selected,
          active: activeKey === localCellKey(row, col),
          merged: Boolean(mergeRange),
          mergeAnchor,
          comment,
          spillRange: record?.spillRange,
          spillWidth: spillSpan?.width,
          spillHeight: spillSpan?.height,
        });
      }
    }
    const freezePane = {
      frozenRows: sheet.panes.frozenRows,
      frozenCols: sheet.panes.frozenCols,
      x: HEADER_WIDTH + panePixelSize(sheet, "col", sheet.panes.frozenCols, zoom),
      y: HEADER_HEIGHT + panePixelSize(sheet, "row", sheet.panes.frozenRows, zoom),
    };

    this.snapshotCache = {
      version: this.version,
      workbookName: this.workbook.metadata.name,
      fileHandleName: this.workbook.fileHandleName,
      activeSheetId: sheet.id,
      activeSheetName: sheet.name,
      sheets: this.workbook.worksheets.map((worksheet) => ({
        id: worksheet.id,
        name: worksheet.name,
        active: worksheet.id === sheet.id,
      })),
      maxRows: EXCEL_MAX_ROWS,
      maxCols: EXCEL_MAX_COLS,
      selection: this.selection,
      viewport: this.viewport,
      visibleCells,
      rowHeaders,
      columnHeaders,
      freezePane,
      formulaText: this.getActiveRaw(),
      activeComment: this.getCellComment(this.selection.active),
      statusText: this.statusText,
      history: {
        canUndo: this.undoStack.length > 0,
        canRedo: this.redoStack.length > 0,
        undoLabel: this.undoStack.at(-1)?.label,
        redoLabel: this.redoStack.at(-1)?.label,
      },
      diagnostics: {
        materializedCells: sheet.cells.size,
        dirtyCells: [...this.signals.values()].filter((signal) => signal.isDirty()).length,
        dependencyEdges: [...this.signals.values()].reduce((total, signal) => total + [...signal.dependencies()].length, 0),
        comments: sheet.comments.length,
      },
    };
    return this.snapshotCache;
  };

  setViewport(partial: Partial<ViewportState>): void {
    this.viewport = {
      ...this.viewport,
      ...partial,
      row: clampInt(partial.row ?? this.viewport.row, 1, EXCEL_MAX_ROWS),
      col: clampInt(partial.col ?? this.viewport.col, 1, EXCEL_MAX_COLS),
      zoom: Math.max(0.5, Math.min(2, partial.zoom ?? this.viewport.zoom)),
    };
    this.bump();
  }

  switchSheet(sheetId: string): void {
    const sheet = getWorksheet(this.workbook, sheetId);
    this.workbook.activeSheetId = sheet.id;
    this.selection = {
      active: { sheetId: sheet.id, row: 1, col: 1 },
      anchor: { sheetId: sheet.id, row: 1, col: 1 },
      focusMode: "grid",
    };
    this.viewport = {
      ...this.viewport,
      row: 1,
      col: 1,
    };
    this.statusText = `Selected ${sheet.name}`;
    this.bump();
  }

  selectCell(address: CellAddress, extend = false): void {
    const normalized = {
      sheetId: address.sheetId,
      row: clampInt(address.row, 1, EXCEL_MAX_ROWS),
      col: clampInt(address.col, 1, EXCEL_MAX_COLS),
    };
    this.selection = {
      active: normalized,
      anchor: extend ? this.selection.anchor : normalized,
      focusMode: "grid",
    };
    this.ensureSelectionVisible(normalized);
    this.bump();
  }

  moveSelection(rowDelta: number, colDelta: number, extend = false, jump = false): void {
    const active = this.selection.active;
    const next = {
      sheetId: active.sheetId,
      row: jump && rowDelta < 0 ? 1 : jump && rowDelta > 0 ? EXCEL_MAX_ROWS : active.row + rowDelta,
      col: jump && colDelta < 0 ? 1 : jump && colDelta > 0 ? EXCEL_MAX_COLS : active.col + colDelta,
    };
    this.selectCell(next, extend);
  }

  setActiveRaw(raw: string, source: WorkbookTransaction["source"] = "user"): void {
    this.setCellRaw(this.selection.active, raw, source);
  }

  setCellRaw(address: CellAddress, raw: string, source: WorkbookTransaction["source"] = "user"): void {
    this.applyCellEdits([{ address, raw }], `${toA1(address)} edit`, source);
  }

  applyCellEdits(edits: CellEdit[], label = "Edit cells", source: WorkbookTransaction["source"] = "user"): void {
    const normalized = this.normalizeEdits(edits);
    if (normalized.length === 0) {
      return;
    }

    const historyEdits = normalized
      .map((edit) => ({
        address: edit.address,
        beforeRaw: this.getCellRaw(edit.address),
        afterRaw: edit.raw,
      }))
      .filter((edit) => edit.beforeRaw !== edit.afterRaw);

    if (historyEdits.length === 0) {
      return;
    }

    for (const edit of historyEdits) {
      this.commitCellRaw(edit.address, edit.afterRaw, source);
    }

    this.recordHistory({
      id: crypto.randomUUID(),
      label,
      source,
      timestamp: Date.now(),
      edits: historyEdits,
    });
    this.statusText = `${label}: ${historyEdits.length} cell${historyEdits.length === 1 ? "" : "s"}`;
    this.bump();
  }

  beginHistoryBatch(label: string, source: WorkbookTransaction["source"] = "user"): void {
    if (this.activeHistoryBatch) {
      throw new Error("A workbook command batch is already active.");
    }
    this.activeHistoryBatch = {
      label,
      source,
      edits: new Map(),
    };
  }

  endHistoryBatch(commit = true): void {
    const batch = this.activeHistoryBatch;
    this.activeHistoryBatch = null;
    if (!batch || !commit || batch.edits.size === 0) {
      return;
    }
    this.pushHistory({
      id: crypto.randomUUID(),
      label: batch.label,
      source: batch.source,
      timestamp: Date.now(),
      edits: [...batch.edits.values()].filter((edit) => edit.beforeRaw !== edit.afterRaw),
    });
    this.bump();
  }

  undo(): void {
    const entry = this.undoStack.pop();
    if (!entry) {
      return;
    }
    for (const edit of [...entry.edits].reverse()) {
      this.commitCellRaw(edit.address, edit.beforeRaw, "system");
    }
    this.redoStack.push(entry);
    this.statusText = `Undid ${entry.label}`;
    this.bump();
  }

  redo(): void {
    const entry = this.redoStack.pop();
    if (!entry) {
      return;
    }
    for (const edit of entry.edits) {
      this.commitCellRaw(edit.address, edit.afterRaw, "system");
    }
    this.undoStack.push(entry);
    this.statusText = `Redid ${entry.label}`;
    this.bump();
  }

  getCellRaw(address: CellAddress): string {
    return getWorksheet(this.workbook, address.sheetId).cells.get(localCellKey(address.row, address.col))?.raw ?? "";
  }

  getSelectionRange(): { sheetId: string; startRow: number; startCol: number; endRow: number; endCol: number } {
    return {
      sheetId: this.selection.active.sheetId,
      startRow: Math.min(this.selection.active.row, this.selection.anchor.row),
      startCol: Math.min(this.selection.active.col, this.selection.anchor.col),
      endRow: Math.max(this.selection.active.row, this.selection.anchor.row),
      endCol: Math.max(this.selection.active.col, this.selection.anchor.col),
    };
  }

  getSelectionRawMatrix(): string[][] {
    const range = this.getSelectionRange();
    const rows: string[][] = [];
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      const values: string[] = [];
      for (let col = range.startCol; col <= range.endCol; col += 1) {
        values.push(this.getCellRaw({ sheetId: range.sheetId, row, col }));
      }
      rows.push(values);
    }
    return rows;
  }

  pasteMatrix(matrix: string[][], source: WorkbookTransaction["source"] = "user"): void {
    const active = this.selection.active;
    const edits: CellEdit[] = [];
    matrix.forEach((rowValues, rowIndex) => {
      rowValues.forEach((raw, colIndex) => {
        const row = active.row + rowIndex;
        const col = active.col + colIndex;
        if (row <= EXCEL_MAX_ROWS && col <= EXCEL_MAX_COLS) {
          edits.push({ address: { sheetId: active.sheetId, row, col }, raw });
        }
      });
    });
    this.applyCellEdits(edits, "Paste", source);
  }

  clearSelection(source: WorkbookTransaction["source"] = "user"): void {
    const range = this.getSelectionRange();
    const edits: CellEdit[] = [];
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      for (let col = range.startCol; col <= range.endCol; col += 1) {
        edits.push({ address: { sheetId: range.sheetId, row, col }, raw: "" });
      }
    }
    this.applyCellEdits(edits, "Clear", source);
  }

  getCellComment(address: CellAddress): CellComment | undefined {
    return getWorksheet(this.workbook, address.sheetId).comments.find((comment) => sameAddress(comment.address, address));
  }

  setActiveComment(text: string, author = "User"): void {
    this.setCellComment(this.selection.active, text, author);
  }

  setCellComment(address: CellAddress, text: string, author = "User"): void {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const trimmed = text.trim();
    if (!trimmed) {
      this.clearCellComment(address);
      return;
    }
    const existing = sheet.comments.find((comment) => sameAddress(comment.address, address));
    const now = new Date().toISOString();
    if (existing) {
      existing.text = trimmed;
      existing.author = author;
      existing.updatedAt = now;
    } else {
      sheet.comments.push({
        id: crypto.randomUUID(),
        address,
        author,
        text: trimmed,
        createdAt: now,
        updatedAt: now,
        kind: "note",
      });
    }
    this.statusText = `Comment updated at ${toA1(address)}`;
    this.bump();
  }

  clearActiveComment(): void {
    this.clearCellComment(this.selection.active);
  }

  clearCellComment(address: CellAddress): void {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const before = sheet.comments.length;
    sheet.comments = sheet.comments.filter((comment) => !sameAddress(comment.address, address));
    if (sheet.comments.length !== before) {
      this.statusText = `Comment cleared at ${toA1(address)}`;
      this.bump();
    }
  }

  private commitCellRaw(address: CellAddress, raw: string, source: WorkbookTransaction["source"]): void {
    const tx: WorkbookTransaction = { id: crypto.randomUUID(), source };
    const signal = this.ensureSignal(address);
    const previousDependencies = [...signal.dependencies()];
    for (const dependency of previousDependencies) {
      this.ensureSignal(dependency).removeDependent(address);
    }

    let value: FormulaValue = raw;
    let parsed: ReturnType<typeof parseFormula> | null = null;
    this.clearSpillAt(address);
    if (raw === "") {
      value = null;
    } else if (raw.startsWith("=")) {
      try {
        parsed = parseFormula(raw, address.sheetId, this.workbook, address);
        signal.setDependencies(parsed.dependencies);
        value = evaluateFormulaAst(parsed.ast, address.sheetId, this.createCalculationContext(address));
      } catch (error) {
        value = excelError("#CALC!", error instanceof Error ? error.message : "Formula parse failed");
      }
    } else {
      value = parseLiteral(raw);
    }

    const materialized = this.materializeValue(address, raw, value, signal.version + 1);
    signal.setRaw(raw, materialized.signalValue, parsed);
    signal.set(materialized.signalValue, tx);
    for (const dependency of signal.dependencies()) {
      this.ensureSignal(dependency).addDependent(address);
    }
    this.markDependentsDirty(address, source === "macro" ? "macro" : "edit");
    if (this.shouldAutoRecalculate()) {
      this.recalculateDirty();
    }
  }

  recalculateAll(reason: DirtyReason = "volatile"): void {
    for (const signal of this.signals.values()) {
      if (signal.getFormula()) {
        signal.markDirty(reason);
      }
    }
    this.recalculateDirty();
    this.statusText = "Workbook recalculated";
    this.bump();
  }

  getCellValue(address: CellAddress): FormulaValue {
    return this.ensureSignal(address).get();
  }

  exportCsv(delimiter = ","): string {
    const sheet = getWorksheet(this.workbook);
    const occupied = [...sheet.cells.values()];
    const maxRow = Math.max(1, ...occupied.map((record) => record.address.row));
    const maxCol = Math.max(1, ...occupied.map((record) => record.address.col));
    const lines: string[] = [];

    for (let row = 1; row <= maxRow; row += 1) {
      const values: string[] = [];
      for (let col = 1; col <= maxCol; col += 1) {
        const value = scalarToDisplay(sheet.cells.get(localCellKey(row, col))?.value ?? null);
        values.push(escapeDelimited(value, delimiter));
      }
      lines.push(values.join(delimiter));
    }
    return lines.join("\n");
  }

  importDelimited(text: string, delimiter: "," | "\t", source: WorkbookTransaction["source"] = "file"): void {
    const sheetId = this.workbook.activeSheetId;
    const rows = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    const edits: CellEdit[] = [];
    rows.forEach((line, rowIndex) =>
      parseDelimitedLine(line, delimiter).forEach((value, colIndex) => {
        edits.push({ address: { sheetId, row: rowIndex + 1, col: colIndex + 1 }, raw: value });
      }),
    );
    this.applyCellEdits(edits, `Import ${delimiter === "\t" ? "TSV" : "CSV"}`, source);
    this.statusText = `Imported ${rows.length} rows`;
    this.bump();
  }

  private seedInitialWorkbook(): void {
    const sheetId = this.workbook.activeSheetId;
    this.setCellRaw({ sheetId, row: 1, col: 1 }, "1200", "system");
    this.setCellRaw({ sheetId, row: 2, col: 1 }, "875", "system");
    this.setCellRaw({ sheetId, row: 3, col: 1 }, "930", "system");
    this.setCellRaw({ sheetId, row: 1, col: 2 }, "Revenue", "system");
    this.setCellRaw({ sheetId, row: 2, col: 2 }, "Costs", "system");
    this.setCellRaw({ sheetId, row: 3, col: 2 }, "Pipeline", "system");
    this.setCellRaw({ sheetId, row: 5, col: 1 }, "=SUM(A1:A3)", "system");
    this.setCellRaw({ sheetId, row: 5, col: 2 }, "Total", "system");
    this.statusText = "Ready";
  }

  private ensureSignal(address: CellAddress): CellSignalImpl {
    const key = cellKey(address);
    let signal = this.signals.get(key);
    if (!signal) {
      signal = new CellSignalImpl(address);
      const record = getCellRecord(this.workbook, address);
      if (record) {
        signal.setRaw(record.raw, record.value, record.raw.startsWith("=") ? this.tryParseFormula(record.raw, address.sheetId, address) : null);
      }
      this.signals.set(key, signal);
    }
    return signal;
  }

  private createCalculationContext(formulaAddress?: CellAddress): CalculationContext {
    return {
      workbook: this.workbook,
      formulaAddress,
      getCellValue: (address) => this.getCellValue(address),
      getRangeValues: (range) => {
        const rows: FormulaScalar[][] = [];
        for (let row = range.startRow; row <= range.endRow; row += 1) {
          const values: FormulaScalar[] = [];
          for (let col = range.startCol; col <= range.endCol; col += 1) {
            const value = this.getCellValue({ sheetId: range.sheetId, row, col });
            values.push(Array.isArray(value) ? excelError("#VALUE!", "Nested arrays are not supported") : value);
          }
          rows.push(values);
        }
        return rows;
      },
    };
  }

  private tryParseFormula(raw: string, sheetId: string, address?: CellAddress): ReturnType<typeof parseFormula> | null {
    try {
      return parseFormula(raw, sheetId, this.workbook, address);
    } catch {
      return null;
    }
  }

  private materializeValue(
    address: CellAddress,
    raw: string,
    value: FormulaValue,
    version: number,
  ): { signalValue: FormulaValue } {
    this.clearSpillForAnchor(address);

    if (!Array.isArray(value)) {
      upsertCellRecord(this.workbook, address, raw, value, version);
      return { signalValue: value };
    }

    const array = normalizeFormulaArray(value);
    if (array.length === 0 || array[0]?.length === 0) {
      const error = excelError("#CALC!", "Dynamic array formula returned an empty array");
      upsertCellRecord(this.workbook, address, raw, error, version);
      return { signalValue: error };
    }

    const spillRange: CellRange = {
      sheetId: address.sheetId,
      startRow: address.row,
      startCol: address.col,
      endRow: address.row + array.length - 1,
      endCol: address.col + array[0].length - 1,
    };

    if (spillRange.endRow > EXCEL_MAX_ROWS || spillRange.endCol > EXCEL_MAX_COLS || this.spillIsBlocked(spillRange, address)) {
      const error = excelError("#SPILL!", "Dynamic array spill range is blocked");
      upsertCellRecord(this.workbook, address, raw, error, version);
      return { signalValue: error };
    }

    const metadata = array.length > 1 || array[0].length > 1 ? { spillRange } : {};
    upsertCellRecord(this.workbook, address, raw, array[0][0] ?? null, version, metadata);

    for (let rowIndex = 0; rowIndex < array.length; rowIndex += 1) {
      for (let colIndex = 0; colIndex < array[rowIndex].length; colIndex += 1) {
        if (rowIndex === 0 && colIndex === 0) {
          continue;
        }
        const spillAddress = {
          sheetId: address.sheetId,
          row: address.row + rowIndex,
          col: address.col + colIndex,
        };
        upsertCellRecord(this.workbook, spillAddress, "", array[rowIndex][colIndex] ?? null, version, {
          spillParent: address,
        });
        const spillSignal = this.ensureSignal(spillAddress);
        spillSignal.setRaw("", array[rowIndex][colIndex] ?? null, null);
      }
    }

    return { signalValue: value };
  }

  private spillIsBlocked(range: CellRange, anchor: CellAddress): boolean {
    const sheet = getWorksheet(this.workbook, range.sheetId);
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      for (let col = range.startCol; col <= range.endCol; col += 1) {
        if (row === anchor.row && col === anchor.col) {
          continue;
        }
        const record = sheet.cells.get(localCellKey(row, col));
        if (!record) {
          continue;
        }
        if (record.spillParent && sameAddress(record.spillParent, anchor)) {
          continue;
        }
        if (record.raw !== "" || record.value !== null || record.formula || record.spillParent) {
          return true;
        }
      }
    }
    return false;
  }

  private clearSpillAt(address: CellAddress): void {
    const record = getWorksheet(this.workbook, address.sheetId).cells.get(localCellKey(address.row, address.col));
    if (record?.spillParent && !sameAddress(record.spillParent, address)) {
      this.clearSpillForAnchor(record.spillParent);
      this.ensureSignal(record.spillParent).markDirty("dependency");
    }
    this.clearSpillForAnchor(address);
  }

  private clearSpillForAnchor(address: CellAddress): void {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const anchorRecord = sheet.cells.get(localCellKey(address.row, address.col));
    if (!anchorRecord?.spillRange) {
      return;
    }
    const range = anchorRecord.spillRange;
    delete anchorRecord.spillRange;
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      for (let col = range.startCol; col <= range.endCol; col += 1) {
        if (row === address.row && col === address.col) {
          continue;
        }
        const key = localCellKey(row, col);
        const record = sheet.cells.get(key);
        if (record?.spillParent && sameAddress(record.spillParent, address)) {
          sheet.cells.delete(key);
          this.signals.delete(cellKey({ sheetId: address.sheetId, row, col }));
        }
      }
    }
  }

  private markDependentsDirty(address: CellAddress, reason: DirtyReason): void {
    const queue = [...this.ensureSignal(address).dependents()];
    const seen = new Set(queue.map(cellKey));
    while (queue.length > 0) {
      const next = queue.shift();
      if (!next) {
        continue;
      }
      const signal = this.ensureSignal(next);
      signal.markDirty(reason === "edit" ? "dependency" : reason);
      for (const dependent of signal.dependents()) {
        const key = cellKey(dependent);
        if (!seen.has(key)) {
          seen.add(key);
          queue.push(dependent);
        }
      }
    }
  }

  private recalculateDirty(): void {
    const dirty = new Map<string, CellSignalImpl>();
    for (const [key, signal] of this.signals) {
      if (signal.isDirty() || signal.isVolatile()) {
        dirty.set(key, signal);
      }
    }
    if (dirty.size === 0) {
      return;
    }

    const indegree = new Map<string, number>();
    const outgoing = new Map<string, string[]>();
    for (const [key, signal] of dirty) {
      indegree.set(key, 0);
      for (const dependency of signal.dependencies()) {
        const dependencyKey = cellKey(dependency);
        if (dirty.has(dependencyKey)) {
          indegree.set(key, (indegree.get(key) ?? 0) + 1);
          const list = outgoing.get(dependencyKey) ?? [];
          list.push(key);
          outgoing.set(dependencyKey, list);
        }
      }
    }

    const queue = [...indegree.entries()].filter(([, degree]) => degree === 0).map(([key]) => key);
    const ordered: CellSignalImpl[] = [];
    while (queue.length > 0) {
      const key = queue.shift();
      if (!key) {
        continue;
      }
      const signal = dirty.get(key);
      if (signal) {
        ordered.push(signal);
      }
      for (const dependentKey of outgoing.get(key) ?? []) {
        const degree = (indegree.get(dependentKey) ?? 0) - 1;
        indegree.set(dependentKey, degree);
        if (degree === 0) {
          queue.push(dependentKey);
        }
      }
    }

    if (ordered.length !== dirty.size) {
      for (const [key, signal] of dirty) {
        if (!ordered.includes(signal)) {
          const circular = excelError("#CALC!", "Circular references require iterative calculation settings");
          signal.set(circular, { id: crypto.randomUUID(), source: "system" });
          upsertCellRecord(this.workbook, signal.address, signal.getRaw(), circular, signal.version);
          dirty.delete(key);
        }
      }
    }

    const ctx = this.createCalculationContext();
    for (const signal of ordered) {
      const result = signal.recompute(ctx);
      const materialized = this.materializeValue(signal.address, signal.getRaw(), result.value, signal.version);
      if (materialized.signalValue !== result.value) {
        signal.set(materialized.signalValue, { id: crypto.randomUUID(), source: "system" });
      }
    }
  }

  private shouldAutoRecalculate(): boolean {
    return this.workbook.calculationSettings.mode !== "manual";
  }

  private rebuildDependencyEdges(): void {
    for (const signal of this.signals.values()) {
      for (const dependency of signal.dependencies()) {
        this.ensureSignal(dependency).addDependent(signal.address);
      }
    }
  }

  private getActiveRaw(): string {
    return getWorksheet(this.workbook).cells.get(localCellKey(this.selection.active.row, this.selection.active.col))?.raw ?? "";
  }

  private normalizeEdits(edits: CellEdit[]): CellEdit[] {
    const byCell = new Map<string, CellEdit>();
    for (const edit of edits) {
      const normalized = {
        address: {
          sheetId: edit.address.sheetId,
          row: clampInt(edit.address.row, 1, EXCEL_MAX_ROWS),
          col: clampInt(edit.address.col, 1, EXCEL_MAX_COLS),
        },
        raw: edit.raw,
      };
      byCell.set(cellKey(normalized.address), normalized);
    }
    return [...byCell.values()];
  }

  private recordHistory(entry: HistoryEntry): void {
    if (entry.source === "system" || entry.source === "file" || entry.edits.length === 0) {
      return;
    }
    if (this.activeHistoryBatch) {
      for (const edit of entry.edits) {
        const key = cellKey(edit.address);
        const existing = this.activeHistoryBatch.edits.get(key);
        this.activeHistoryBatch.edits.set(key, {
          address: edit.address,
          beforeRaw: existing?.beforeRaw ?? edit.beforeRaw,
          afterRaw: edit.afterRaw,
        });
      }
      return;
    }
    this.pushHistory(entry);
  }

  private pushHistory(entry: HistoryEntry): void {
    if (entry.edits.length === 0) {
      return;
    }
    this.undoStack.push(entry);
    this.redoStack.length = 0;
  }

  private ensureSelectionVisible(address: CellAddress): void {
    const zoom = this.viewport.zoom;
    const visibleRows = Math.max(1, Math.floor((this.viewport.height - HEADER_HEIGHT) / (DEFAULT_ROW_HEIGHT * zoom)));
    const visibleCols = Math.max(1, Math.floor((this.viewport.width - HEADER_WIDTH) / (DEFAULT_COL_WIDTH * zoom)));
    let row = this.viewport.row;
    let col = this.viewport.col;
    if (address.row < row) {
      row = address.row;
    } else if (address.row >= row + visibleRows) {
      row = Math.max(1, address.row - visibleRows + 1);
    }
    if (address.col < col) {
      col = address.col;
    } else if (address.col >= col + visibleCols) {
      col = Math.max(1, address.col - visibleCols + 1);
    }
    this.viewport = { ...this.viewport, row, col };
  }

  private bump(): void {
    this.version += 1;
    for (const subscriber of this.subscribers) {
      subscriber();
    }
  }
}

export const workbookStore = new WorkbookStore();

function parseLiteral(raw: string): FormulaValue {
  const trimmed = raw.trim();
  if (trimmed === "") {
    return null;
  }
  if (/^(?:true|false)$/i.test(trimmed)) {
    return /^true$/i.test(trimmed);
  }
  const number = Number(trimmed);
  if (Number.isFinite(number) && trimmed !== "") {
    return number;
  }
  return raw;
}

function normalizeFormulaArray(value: FormulaArray): FormulaArray {
  const width = Math.max(0, ...value.map((row) => row.length));
  return value.map((row) => Array.from({ length: width }, (_cell, index) => row[index] ?? null));
}

function sameAddress(left: CellAddress, right: CellAddress): boolean {
  return left.sheetId === right.sheetId && left.row === right.row && left.col === right.col;
}

function clampInt(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, Math.trunc(value)));
}

type RowLayout = {
  row: number;
  y: number;
  height: number;
};

type ColumnLayout = {
  col: number;
  x: number;
  width: number;
};

function buildVisibleRows(sheet: WorkbookModel["worksheets"][number], startRow: number, viewportHeight: number, zoom: number): RowLayout[] {
  const rows: RowLayout[] = [];
  let row = startRow;
  let y = HEADER_HEIGHT;
  const limit = viewportHeight + DEFAULT_ROW_HEIGHT * zoom * BUFFER_ROWS;
  while (row <= EXCEL_MAX_ROWS && y < limit) {
    if (!isRowHidden(sheet, row)) {
      const height = rowHeight(sheet, row, zoom);
      rows.push({ row, y, height });
      y += height;
    }
    row += 1;
  }
  return rows;
}

function buildVisibleColumns(sheet: WorkbookModel["worksheets"][number], startCol: number, viewportWidth: number, zoom: number): ColumnLayout[] {
  const columns: ColumnLayout[] = [];
  let col = startCol;
  let x = HEADER_WIDTH;
  const limit = viewportWidth + DEFAULT_COL_WIDTH * zoom * BUFFER_COLS;
  while (col <= EXCEL_MAX_COLS && x < limit) {
    if (!isColumnHidden(sheet, col)) {
      const width = columnWidth(sheet, col, zoom);
      columns.push({ col, x, width });
      x += width;
    }
    col += 1;
  }
  return columns;
}

function buildMergeLookup(ranges: CellRange[]): { byCell: Map<string, CellRange> } {
  const byCell = new Map<string, CellRange>();
  for (const range of ranges) {
    const rowLimit = Math.min(range.endRow, range.startRow + 250);
    const colLimit = Math.min(range.endCol, range.startCol + 250);
    for (let row = range.startRow; row <= rowLimit; row += 1) {
      for (let col = range.startCol; col <= colLimit; col += 1) {
        byCell.set(localCellKey(row, col), range);
      }
    }
  }
  return { byCell };
}

function buildCommentLookup(comments: CellComment[]): Map<string, CellComment> {
  return new Map(comments.map((comment) => [localCellKey(comment.address.row, comment.address.col), comment]));
}

function mergedCellSize(
  range: CellRange,
  rows: Map<number, RowLayout>,
  columns: Map<number, ColumnLayout>,
  fallbackRow: RowLayout,
  fallbackColumn: ColumnLayout,
): { width: number; height: number } {
  let width = 0;
  let height = 0;
  for (let col = range.startCol; col <= range.endCol; col += 1) {
    width += columns.get(col)?.width ?? 0;
  }
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    height += rows.get(row)?.height ?? 0;
  }
  return {
    width: width || fallbackColumn.width,
    height: height || fallbackRow.height,
  };
}

function panePixelSize(sheet: WorkbookModel["worksheets"][number], axis: "row" | "col", count: number, zoom: number): number {
  let total = 0;
  for (let index = 1; index <= count; index += 1) {
    if (axis === "row" && !isRowHidden(sheet, index)) {
      total += rowHeight(sheet, index, zoom);
    }
    if (axis === "col" && !isColumnHidden(sheet, index)) {
      total += columnWidth(sheet, index, zoom);
    }
  }
  return total;
}

function rowHeight(sheet: WorkbookModel["worksheets"][number], row: number, zoom: number): number {
  return Math.max(4, sheet.rowMetadata.get(row)?.height ?? DEFAULT_ROW_HEIGHT) * zoom;
}

function columnWidth(sheet: WorkbookModel["worksheets"][number], col: number, zoom: number): number {
  return Math.max(8, sheet.columnMetadata.get(col)?.width ?? DEFAULT_COL_WIDTH) * zoom;
}

function isRowHidden(sheet: WorkbookModel["worksheets"][number], row: number): boolean {
  return sheet.hiddenRows.has(row) || sheet.rowMetadata.get(row)?.hidden === true;
}

function isColumnHidden(sheet: WorkbookModel["worksheets"][number], col: number): boolean {
  return sheet.hiddenColumns.has(col) || sheet.columnMetadata.get(col)?.hidden === true;
}

function escapeDelimited(value: string, delimiter: string): string {
  const safeValue = /^[=+\-@]/.test(value) ? `'${value}` : value;
  if (safeValue.includes(delimiter) || safeValue.includes("\n") || safeValue.includes('"')) {
    return `"${safeValue.replace(/"/g, '""')}"`;
  }
  return safeValue;
}

function parseDelimitedLine(line: string, delimiter: "," | "\t"): string[] {
  const result: string[] = [];
  let value = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];
    if (char === '"' && inQuotes && line[i + 1] === '"') {
      value += '"';
      i += 1;
      continue;
    }
    if (char === '"') {
      inQuotes = !inQuotes;
      continue;
    }
    if (char === delimiter && !inQuotes) {
      result.push(value);
      value = "";
      continue;
    }
    value += char;
  }
  result.push(value);
  return result;
}
