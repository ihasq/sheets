import { evaluateFormulaAst } from "../formula/evaluator";
import { parseFormula } from "../formula/parser";
import { cellKey, localCellKey, normalizeRange, parseA1Reference, toA1 } from "../model/addresses";
import {
  conditionalFormattingSummaryForCell,
  createGreaterThanConditionalFormattingRule,
  matchingConditionalFormatForCell,
  nextConditionalFormattingPriority,
  removeConditionalFormattingForCell,
  type ConditionalFormattingSummary,
} from "../model/conditionalFormatting";
import {
  createNumberBetweenDataValidationRule,
  createListDataValidationRule,
  type DataValidationSummary,
  removeValidationForCell,
  validateCellInput,
  validationSummaryForCell,
  type NumberValidationKind,
} from "../model/dataValidation";
import { appendAlignmentStyle, appendDifferentialFormat, appendNumberFormatStyle, type CellAlignmentDefinition, type NumberFormatPreset } from "../model/styleEditing";
import {
  createCellStyleResolver,
  createDifferentialStyleResolver,
  formatCellDisplay,
  mergeResolvedCellStyles,
  type ResolvedCellStyle,
} from "../model/styleResolver";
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
  type CellRecord,
  type CellSignal,
  type CellValue,
  type ColumnMetadata,
  type DirtyReason,
  type FormulaScalar,
  type FormulaArray,
  type FormulaValue,
  type RowMetadata,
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
  searchMatch: boolean;
  activeSearchMatch: boolean;
  spillRange?: CellRange;
  spillWidth?: number;
  spillHeight?: number;
  style?: ResolvedCellStyle;
  formula?: string;
};

export type SearchOptions = {
  matchCase: boolean;
  wholeCell: boolean;
};

export type SearchMatch = {
  address: CellAddress;
  sheetName: string;
  a1: string;
  raw: string;
  text: string;
};

type SearchState = {
  query: string;
  options: SearchOptions;
  matches: SearchMatch[];
  activeIndex: number;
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
  activeCellStyle?: ResolvedCellStyle;
  activeCellStyleId?: string;
  activeDataValidation?: DataValidationSummary;
  activeConditionalFormat?: ConditionalFormattingSummary;
  activeSheetProtected: boolean;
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
  layout: {
    activeRow: number;
    activeCol: number;
    rowHeight: number;
    columnWidth: number;
    rowHidden: boolean;
    columnHidden: boolean;
  };
  pageSetup: {
    orientation: "portrait" | "landscape";
    paperSize: "letter" | "a4";
    margins: "normal" | "narrow" | "wide" | "custom";
    printGridLines: boolean;
  };
  calculation: {
    mode: WorkbookModel["calculationSettings"]["mode"];
    iterative: boolean;
    maxIterations: number;
  };
  search: {
    query: string;
    count: number;
    activeIndex: number;
    activeMatch?: SearchMatch;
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
  private search: SearchState = {
    query: "",
    options: {
      matchCase: false,
      wholeCell: false,
    },
    matches: [] as SearchMatch[],
    activeIndex: -1,
  };
  private readonly filteredRows = new Map<string, Set<number>>();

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
    const visibleRows = buildVisibleRows(sheet, rowStart, this.viewport.height, zoom, sheet.panes.frozenRows);
    const visibleColumns = buildVisibleColumns(sheet, colStart, this.viewport.width, zoom, sheet.panes.frozenCols);
    const visibleRowsByNumber = new Map(visibleRows.map((row) => [row.row, row]));
    const visibleColumnsByNumber = new Map(visibleColumns.map((column) => [column.col, column]));
    const resolveCellStyle = createCellStyleResolver(this.workbook.styles[0]?.sourceXml);
    const resolveDxfStyle = createDifferentialStyleResolver(this.workbook.styles[0]?.sourceXml);
    const merges = buildMergeLookup(sheet.mergedCells);
    const comments = buildCommentLookup(sheet.comments);
    const searchMatchKeys = new Set(
      this.search.matches
        .filter((match) => match.address.sheetId === sheet.id)
        .map((match) => localCellKey(match.address.row, match.address.col)),
    );
    const activeSearchMatch = this.search.matches[this.search.activeIndex];
    const activeSearchKey =
      activeSearchMatch?.address.sheetId === sheet.id ? localCellKey(activeSearchMatch.address.row, activeSearchMatch.address.col) : "";
    const activeRow = this.selection.active.sheetId === sheet.id ? this.selection.active.row : 1;
    const activeCol = this.selection.active.sheetId === sheet.id ? this.selection.active.col : 1;
    const activeRecord = sheet.cells.get(localCellKey(activeRow, activeCol));
    const activeCellStyle = resolveCellStyle(activeRecord?.styleId);
    const activeValidation = validationSummaryForCell(sheet.dataValidation, { sheetId: sheet.id, row: activeRow, col: activeCol });
    const activeConditionalFormat = conditionalFormattingSummaryForCell(sheet.conditionalFormatting, {
      sheetId: sheet.id,
      row: activeRow,
      col: activeCol,
    });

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
        const key = localCellKey(row, col);
        const raw = record?.raw ?? "";
        const value = record?.value ?? null;
        const baseStyle = resolveCellStyle(record?.styleId);
        const conditionalStyle = resolveDxfStyle(
          matchingConditionalFormatForCell(sheet.conditionalFormatting, { sheetId: sheet.id, row, col }, value)?.dxfId,
        );
        const style = mergeResolvedCellStyles(baseStyle, conditionalStyle);
        const selected = row >= minSelectedRow && row <= maxSelectedRow && col >= minSelectedCol && col <= maxSelectedCol;
        const span = mergeRange ? mergedCellSize(mergeRange, visibleRowsByNumber, visibleColumnsByNumber, rowLayout, columnLayout) : null;
        const spillSpan = record?.spillRange
          ? mergedCellSize(record.spillRange, visibleRowsByNumber, visibleColumnsByNumber, rowLayout, columnLayout)
          : null;
        visibleCells.push({
          address: { sheetId: sheet.id, row, col },
          a1: toA1({ row, col }),
          text: formatCellDisplay(value, style, this.workbook.metadata.dateSystem),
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
          searchMatch: searchMatchKeys.has(key),
          activeSearchMatch: activeSearchKey === key,
          spillRange: record?.spillRange,
          spillWidth: spillSpan?.width,
          spillHeight: spillSpan?.height,
          style,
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
      activeCellStyle,
      activeCellStyleId: activeRecord?.styleId,
      activeDataValidation: activeValidation,
      activeConditionalFormat,
      activeSheetProtected: Boolean(sheet.sheetProtection?.attributes.sheet === "1"),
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
      layout: {
        activeRow,
        activeCol,
        rowHeight: rowHeight(sheet, activeRow, 1),
        columnWidth: columnWidth(sheet, activeCol, 1),
        rowHidden: isRowHidden(sheet, activeRow),
        columnHidden: isColumnHidden(sheet, activeCol),
      },
      pageSetup: pageSetupSnapshot(sheet),
      calculation: {
        mode: this.workbook.calculationSettings.mode,
        iterative: this.workbook.calculationSettings.iterative,
        maxIterations: this.workbook.calculationSettings.maxIterations,
      },
      search: {
        query: this.search.query,
        count: this.search.matches.length,
        activeIndex: this.search.activeIndex,
        activeMatch: this.search.matches[this.search.activeIndex],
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
    this.setSelectionAddress(address, extend);
    this.bump();
  }

  selectRow(row: number, extend = false): void {
    const sheet = getWorksheet(this.workbook);
    const normalizedRow = clampInt(row, 1, EXCEL_MAX_ROWS);
    const active = { sheetId: sheet.id, row: normalizedRow, col: 1 };
    const anchor = extend && this.selection.anchor.sheetId === sheet.id ? this.selection.anchor : { sheetId: sheet.id, row: normalizedRow, col: EXCEL_MAX_COLS };
    this.selection = {
      active,
      anchor,
      focusMode: "grid",
    };
    this.ensureSelectionVisible(active);
    this.statusText = `Selected row ${normalizedRow}`;
    this.bump();
  }

  selectColumn(col: number, extend = false): void {
    const sheet = getWorksheet(this.workbook);
    const normalizedCol = clampInt(col, 1, EXCEL_MAX_COLS);
    const active = { sheetId: sheet.id, row: 1, col: normalizedCol };
    const anchor = extend && this.selection.anchor.sheetId === sheet.id ? this.selection.anchor : { sheetId: sheet.id, row: EXCEL_MAX_ROWS, col: normalizedCol };
    this.selection = {
      active,
      anchor,
      focusMode: "grid",
    };
    this.ensureSelectionVisible(active);
    this.statusText = `Selected column ${toA1({ row: 1, col: normalizedCol }).replace("1", "")}`;
    this.bump();
  }

  selectAllCells(): void {
    const sheet = getWorksheet(this.workbook);
    const active = { sheetId: sheet.id, row: 1, col: 1 };
    this.selection = {
      active,
      anchor: { sheetId: sheet.id, row: EXCEL_MAX_ROWS, col: EXCEL_MAX_COLS },
      focusMode: "grid",
    };
    this.ensureSelectionVisible(active);
    this.statusText = "Selected all cells";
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

    const protectedEdit =
      source === "file" || source === "system"
        ? undefined
        : historyEdits.find((edit) => getWorksheet(this.workbook, edit.address.sheetId).sheetProtection?.attributes.sheet === "1");
    if (protectedEdit) {
      this.statusText = `Sheet is protected. Unprotect ${getWorksheet(this.workbook, protectedEdit.address.sheetId).name} before editing.`;
      this.bump();
      return;
    }

    const invalidEdit =
      source === "file" || source === "system"
        ? undefined
        : historyEdits
            .map((edit) => {
              const sheet = getWorksheet(this.workbook, edit.address.sheetId);
              const validation = validateCellInput(sheet.dataValidation, edit.address, edit.afterRaw);
              return validation.valid ? undefined : { edit, validation };
            })
            .find(Boolean);
    if (invalidEdit) {
      this.statusText = invalidEdit.validation.message ?? `Invalid value for ${toA1(invalidEdit.edit.address)}`;
      this.bump();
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

  findCells(query: string, options: Partial<SearchOptions> = {}): SearchMatch[] {
    const nextOptions = { ...this.search.options, ...options };
    const normalized = query.trim();
    if (!normalized) {
      this.search = {
        query: "",
        options: nextOptions,
        matches: [],
        activeIndex: -1,
      };
      this.statusText = "Search cleared";
      this.bump();
      return [];
    }

    const matches = this.collectSearchMatches(normalized, nextOptions);
    this.search = {
      query: normalized,
      options: nextOptions,
      matches,
      activeIndex: matches.length > 0 ? 0 : -1,
    };
    if (matches.length > 0) {
      this.setSelectionAddress(matches[0].address);
      this.statusText = `Found 1 of ${matches.length}: ${matches[0].sheetName}!${matches[0].a1}`;
    } else {
      this.statusText = `No matches for "${normalized}"`;
    }
    this.bump();
    return matches;
  }

  findNext(direction: 1 | -1 = 1): SearchMatch | undefined {
    if (!this.search.query) {
      this.statusText = "Enter search text";
      this.bump();
      return undefined;
    }
    if (this.search.matches.length === 0) {
      this.findCells(this.search.query, this.search.options);
      return this.search.matches[this.search.activeIndex];
    }

    const count = this.search.matches.length;
    this.search = {
      ...this.search,
      activeIndex: (this.search.activeIndex + direction + count) % count,
    };
    const match = this.search.matches[this.search.activeIndex];
    this.setSelectionAddress(match.address);
    this.statusText = `Found ${this.search.activeIndex + 1} of ${count}: ${match.sheetName}!${match.a1}`;
    this.bump();
    return match;
  }

  replaceCurrentSearch(replacement: string): void {
    const match = this.search.matches[this.search.activeIndex];
    if (!this.search.query || !match) {
      this.statusText = "No active search match to replace";
      this.bump();
      return;
    }

    const beforeRaw = this.getCellRaw(match.address);
    const afterRaw = replaceText(beforeRaw, this.search.query, replacement, this.search.options, false);
    if (afterRaw === beforeRaw) {
      this.statusText = `Active match at ${match.sheetName}!${match.a1} is not replaceable`;
      this.bump();
      return;
    }

    this.applyCellEdits([{ address: match.address, raw: afterRaw }], `Replace ${match.a1}`);
    this.refreshSearchAfterReplacement(`Replaced ${match.sheetName}!${match.a1}`);
  }

  replaceAllSearch(query: string, replacement: string, options: Partial<SearchOptions> = {}): number {
    const nextOptions = { ...this.search.options, ...options };
    const normalized = query.trim();
    if (!normalized) {
      this.statusText = "Enter search text";
      this.bump();
      return 0;
    }

    const matches = this.collectSearchMatches(normalized, nextOptions);
    const edits = matches
      .map((match) => ({
        address: match.address,
        raw: replaceText(this.getCellRaw(match.address), normalized, replacement, nextOptions, true),
      }))
      .filter((edit) => edit.raw !== this.getCellRaw(edit.address));

    this.search = {
      query: normalized,
      options: nextOptions,
      matches,
      activeIndex: matches.length > 0 ? 0 : -1,
    };

    if (edits.length === 0) {
      this.statusText = `No replaceable matches for "${normalized}"`;
      this.bump();
      return 0;
    }

    this.applyCellEdits(edits, "Replace all");
    this.refreshSearchAfterReplacement(`Replaced ${edits.length} cell${edits.length === 1 ? "" : "s"}`);
    return edits.length;
  }

  goToReference(reference: string): CellAddress | undefined {
    try {
      const address = this.parseWorkbookCellReference(reference);
      const normalized = this.setSelectionAddress(address);
      const sheet = getWorksheet(this.workbook, normalized.sheetId);
      this.statusText = `Jumped to ${sheet.name}!${toA1(normalized)}`;
      this.bump();
      return normalized;
    } catch (error) {
      this.statusText = error instanceof Error ? error.message : "Invalid cell reference";
      this.bump();
      return undefined;
    }
  }

  setActiveRowHeight(height: number): void {
    this.setRowHeight(this.selection.active.row, height);
  }

  setRowHeight(row: number, height: number): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    const targetRow = clampInt(row, 1, EXCEL_MAX_ROWS);
    const normalizedHeight = Math.max(4, Math.min(409, Math.round(height)));
    const existing = sheet.rowMetadata.get(targetRow) ?? {};
    sheet.rowMetadata.set(targetRow, {
      ...existing,
      height: normalizedHeight,
    });
    this.statusText = `Set row ${targetRow} height to ${normalizedHeight}px`;
    this.bump();
  }

  setActiveColumnWidth(width: number): void {
    this.setColumnWidth(this.selection.active.col, width);
  }

  setColumnWidth(col: number, width: number): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    const targetCol = clampInt(col, 1, EXCEL_MAX_COLS);
    const normalizedWidth = Math.max(8, Math.min(512, Math.round(width)));
    const existing = sheet.columnMetadata.get(targetCol) ?? {};
    sheet.columnMetadata.set(targetCol, {
      ...existing,
      width: normalizedWidth,
    });
    this.statusText = `Set column ${toA1({ row: 1, col: targetCol }).replace("1", "")} width to ${normalizedWidth}px`;
    this.bump();
  }

  setActiveSheetPageOrientation(orientation: "portrait" | "landscape"): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.pageSetup.pageSetup = {
      ...sheet.pageSetup.pageSetup,
      orientation,
    };
    this.statusText = `Page orientation set to ${orientation}`;
    this.bump();
  }

  setActiveSheetPaperSize(paperSize: "letter" | "a4"): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.pageSetup.pageSetup = {
      ...sheet.pageSetup.pageSetup,
      paperSize: paperSize === "a4" ? "9" : "1",
    };
    this.statusText = `Paper size set to ${paperSize === "a4" ? "A4" : "Letter"}`;
    this.bump();
  }

  setActiveSheetMarginsPreset(preset: "normal" | "narrow" | "wide"): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.pageSetup.pageMargins = marginsPresetAttributes(preset);
    this.statusText = `Margins set to ${preset}`;
    this.bump();
  }

  setActiveSheetPrintGridLines(enabled: boolean): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.pageSetup.printOptions = {
      ...sheet.pageSetup.printOptions,
      gridLines: enabled ? "1" : "0",
    };
    this.statusText = enabled ? "Print gridlines enabled" : "Print gridlines disabled";
    this.bump();
  }

  freezePanesAtSelection(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    sheet.panes = {
      frozenRows: Math.max(0, active.row - 1),
      frozenCols: Math.max(0, active.col - 1),
    };
    this.viewport = {
      ...this.viewport,
      row: Math.max(this.viewport.row, sheet.panes.frozenRows + 1),
      col: Math.max(this.viewport.col, sheet.panes.frozenCols + 1),
    };
    this.statusText =
      sheet.panes.frozenRows === 0 && sheet.panes.frozenCols === 0
        ? "Freeze panes cleared at A1"
        : `Frozen panes above and left of ${toA1(active)}`;
    this.bump();
  }

  freezeTopRow(): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.panes = {
      frozenRows: 1,
      frozenCols: 0,
    };
    this.viewport = {
      ...this.viewport,
      row: Math.max(this.viewport.row, 2),
    };
    this.statusText = "Frozen top row";
    this.bump();
  }

  freezeFirstColumn(): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.panes = {
      frozenRows: 0,
      frozenCols: 1,
    };
    this.viewport = {
      ...this.viewport,
      col: Math.max(this.viewport.col, 2),
    };
    this.statusText = "Frozen first column";
    this.bump();
  }

  unfreezePanes(): void {
    const sheet = getWorksheet(this.workbook);
    sheet.panes = {
      frozenRows: 0,
      frozenCols: 0,
    };
    this.statusText = "Unfrozen panes";
    this.bump();
  }

  insertActiveRow(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const row = clampInt(active.row, 1, EXCEL_MAX_ROWS);
    const occupied = [...sheet.cells.values()].filter((record) => record.address.row >= row && record.address.row < EXCEL_MAX_ROWS);
    const edits: CellEdit[] = occupied
      .sort((left, right) => right.address.row - left.address.row || right.address.col - left.address.col)
      .map((record) => ({
        address: { sheetId: sheet.id, row: record.address.row + 1, col: record.address.col },
        raw: record.raw,
      }));
    for (const record of occupied.filter((candidate) => candidate.address.row === row)) {
      edits.push({ address: record.address, raw: "" });
    }
    this.shiftRowMetadata(sheet, row, 1);
    this.shiftRowsInSheetStructures(sheet, row, 1);
    this.applyCellEdits(edits, `Insert row ${row}`);
    this.setSelectionAddress({ ...active, row });
    this.statusText = `Inserted row ${row}`;
    this.bump();
  }

  deleteActiveRow(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const row = clampInt(active.row, 1, EXCEL_MAX_ROWS);
    const range = this.getUsedRange(sheet);
    const occupied = [...sheet.cells.values()];
    const edits: CellEdit[] = [];
    if (range) {
      const rowsToShift = occupied
        .filter((record) => record.address.row > row && record.address.row <= range.endRow)
        .sort((left, right) => left.address.row - right.address.row || left.address.col - right.address.col);
      for (const record of rowsToShift) {
        edits.push({
          address: { sheetId: sheet.id, row: record.address.row - 1, col: record.address.col },
          raw: record.raw,
        });
      }
      for (const record of occupied.filter((candidate) => candidate.address.row === range.endRow)) {
        edits.push({ address: record.address, raw: "" });
      }
    }
    this.shiftRowMetadata(sheet, row + 1, -1);
    this.shiftRowsInSheetStructures(sheet, row + 1, -1);
    this.applyCellEdits(edits, `Delete row ${row}`);
    this.setSelectionAddress({ ...active, row: Math.min(row, EXCEL_MAX_ROWS) });
    this.statusText = `Deleted row ${row}`;
    this.bump();
  }

  insertActiveColumn(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const col = clampInt(active.col, 1, EXCEL_MAX_COLS);
    const occupied = [...sheet.cells.values()].filter((record) => record.address.col >= col && record.address.col < EXCEL_MAX_COLS);
    const edits: CellEdit[] = occupied
      .sort((left, right) => right.address.col - left.address.col || right.address.row - left.address.row)
      .map((record) => ({
        address: { sheetId: sheet.id, row: record.address.row, col: record.address.col + 1 },
        raw: record.raw,
      }));
    for (const record of occupied.filter((candidate) => candidate.address.col === col)) {
      edits.push({ address: record.address, raw: "" });
    }
    this.shiftColumnMetadata(sheet, col, 1);
    this.shiftColumnsInSheetStructures(sheet, col, 1);
    this.applyCellEdits(edits, `Insert column ${toA1({ row: 1, col }).replace("1", "")}`);
    this.setSelectionAddress({ ...active, col });
    this.statusText = `Inserted column ${toA1({ row: 1, col }).replace("1", "")}`;
    this.bump();
  }

  deleteActiveColumn(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const col = clampInt(active.col, 1, EXCEL_MAX_COLS);
    const range = this.getUsedRange(sheet);
    const occupied = [...sheet.cells.values()];
    const edits: CellEdit[] = [];
    if (range) {
      const columnsToShift = occupied
        .filter((record) => record.address.col > col && record.address.col <= range.endCol)
        .sort((left, right) => left.address.col - right.address.col || left.address.row - right.address.row);
      for (const record of columnsToShift) {
        edits.push({
          address: { sheetId: sheet.id, row: record.address.row, col: record.address.col - 1 },
          raw: record.raw,
        });
      }
      for (const record of occupied.filter((candidate) => candidate.address.col === range.endCol)) {
        edits.push({ address: record.address, raw: "" });
      }
    }
    this.shiftColumnMetadata(sheet, col + 1, -1);
    this.shiftColumnsInSheetStructures(sheet, col + 1, -1);
    this.applyCellEdits(edits, `Delete column ${toA1({ row: 1, col }).replace("1", "")}`);
    this.setSelectionAddress({ ...active, col: Math.min(col, EXCEL_MAX_COLS) });
    this.statusText = `Deleted column ${toA1({ row: 1, col }).replace("1", "")}`;
    this.bump();
  }

  hideActiveRow(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const existing = sheet.rowMetadata.get(active.row) ?? {};
    sheet.rowMetadata.set(active.row, {
      ...existing,
      hidden: true,
    });
    sheet.hiddenRows.add(active.row);
    const nextRow = this.findNearestVisibleRow(sheet, active.row);
    this.setSelectionAddress({ ...active, row: nextRow });
    this.statusText = `Hidden row ${active.row}`;
    this.bump();
  }

  hideActiveColumn(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const existing = sheet.columnMetadata.get(active.col) ?? {};
    sheet.columnMetadata.set(active.col, {
      ...existing,
      hidden: true,
    });
    sheet.hiddenColumns.add(active.col);
    const nextCol = this.findNearestVisibleColumn(sheet, active.col);
    this.setSelectionAddress({ ...active, col: nextCol });
    this.statusText = `Hidden column ${toA1({ row: 1, col: active.col }).replace("1", "")}`;
    this.bump();
  }

  unhideAllRowsAndColumns(): void {
    const sheet = getWorksheet(this.workbook);
    sheet.hiddenRows.clear();
    sheet.hiddenColumns.clear();
    this.filteredRows.delete(sheet.id);
    for (const [row, metadata] of sheet.rowMetadata) {
      if (metadata.hidden) {
        sheet.rowMetadata.set(row, { ...metadata, hidden: false });
      }
    }
    for (const [col, metadata] of sheet.columnMetadata) {
      if (metadata.hidden) {
        sheet.columnMetadata.set(col, { ...metadata, hidden: false });
      }
    }
    this.statusText = "Unhid all rows and columns";
    this.bump();
  }

  unhideHiddenRowsNearActive(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const rows = this.hiddenRowsAdjacentTo(sheet, active.row);
    if (rows.length === 0) {
      this.statusText = `No hidden rows adjacent to row ${active.row}`;
      this.bump();
      return;
    }
    for (const row of rows) {
      sheet.hiddenRows.delete(row);
      const metadata = sheet.rowMetadata.get(row);
      if (metadata?.hidden) {
        sheet.rowMetadata.set(row, { ...metadata, hidden: false });
      }
    }
    this.statusText = rows.length === 1 ? `Unhid row ${rows[0]}` : `Unhid ${rows.length} hidden rows near row ${active.row}`;
    this.bump();
  }

  unhideHiddenColumnsNearActive(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const columns = this.hiddenColumnsAdjacentTo(sheet, active.col);
    if (columns.length === 0) {
      this.statusText = `No hidden columns adjacent to column ${toA1({ row: 1, col: active.col }).replace("1", "")}`;
      this.bump();
      return;
    }
    for (const col of columns) {
      sheet.hiddenColumns.delete(col);
      const metadata = sheet.columnMetadata.get(col);
      if (metadata?.hidden) {
        sheet.columnMetadata.set(col, { ...metadata, hidden: false });
      }
    }
    const activeLabel = toA1({ row: 1, col: active.col }).replace("1", "");
    this.statusText =
      columns.length === 1
        ? `Unhid column ${toA1({ row: 1, col: columns[0] }).replace("1", "")}`
        : `Unhid ${columns.length} hidden columns near column ${activeLabel}`;
    this.bump();
  }

  filterActiveColumn(query: string): number {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    const normalized = query.trim();
    this.clearFilterRows(sheet);
    if (!normalized) {
      sheet.autoFilters = [];
      this.statusText = "Filter cleared";
      this.bump();
      return 0;
    }

    const range = this.getUsedRange(sheet);
    if (!range) {
      this.statusText = "No data to filter";
      this.bump();
      return 0;
    }

    const filterColumn = this.selection.active.col;
    const needle = normalized.toLocaleLowerCase();
    const nextFilteredRows = new Set<number>();
    for (let row = range.startRow + 1; row <= range.endRow; row += 1) {
      const record = sheet.cells.get(localCellKey(row, filterColumn));
      const raw = record?.raw ?? "";
      const display = scalarToDisplay(record?.value ?? null);
      const haystack = `${raw}\n${display}`.toLocaleLowerCase();
      if (!haystack.includes(needle)) {
        sheet.hiddenRows.add(row);
        nextFilteredRows.add(row);
      }
    }

    this.filteredRows.set(sheet.id, nextFilteredRows);
    sheet.autoFilters = [{ range }];
    this.statusText = `Filtered ${toA1({ row: 1, col: filterColumn }).replace("1", "")} by "${normalized}"`;
    this.bump();
    return nextFilteredRows.size;
  }

  clearActiveFilter(): void {
    const sheet = getWorksheet(this.workbook);
    this.clearFilterRows(sheet);
    sheet.autoFilters = [];
    this.statusText = "Filter cleared";
    this.bump();
  }

  setActiveCellListValidation(values: string[]): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const normalized = values.map((value) => value.trim()).filter(Boolean);
    if (normalized.length === 0) {
      this.statusText = "Data validation list is empty";
      this.bump();
      return;
    }
    sheet.dataValidation = removeValidationForCell(sheet.dataValidation, active);
    sheet.dataValidation.push(createListDataValidationRule(active, normalized));
    this.statusText = `Data validation list set at ${toA1(active)}`;
    this.bump();
  }

  setActiveCellNumberBetweenValidation(kind: NumberValidationKind, minimum: number, maximum: number): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    if (!Number.isFinite(minimum) || !Number.isFinite(maximum)) {
      this.statusText = "Data validation number bounds are invalid";
      this.bump();
      return;
    }
    if (minimum > maximum) {
      this.statusText = "Data validation minimum must be less than or equal to maximum";
      this.bump();
      return;
    }
    sheet.dataValidation = removeValidationForCell(sheet.dataValidation, active);
    sheet.dataValidation.push(createNumberBetweenDataValidationRule(active, kind, minimum, maximum));
    this.statusText = `Data validation ${kind} range set at ${toA1(active)}`;
    this.bump();
  }

  clearActiveCellDataValidation(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const before = sheet.dataValidation.length;
    sheet.dataValidation = removeValidationForCell(sheet.dataValidation, active);
    this.statusText = before === sheet.dataValidation.length ? `No data validation at ${toA1(active)}` : `Data validation cleared at ${toA1(active)}`;
    this.bump();
  }

  setActiveCellGreaterThanConditionalFormat(threshold: number): void {
    const active = this.selection.active;
    if (!Number.isFinite(threshold)) {
      this.statusText = "Conditional formatting threshold is invalid";
      this.bump();
      return;
    }
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const styleResult = appendDifferentialFormat(this.workbook.styles[0]?.sourceXml, {
      fillColor: "#FFF2CC",
      textColor: "#7A4D00",
    });
    if (this.workbook.styles[0]) {
      this.workbook.styles[0].sourceXml = styleResult.sourceXml;
    } else {
      this.workbook.styles.push({ sourceXml: styleResult.sourceXml });
    }

    sheet.conditionalFormatting = removeConditionalFormattingForCell(sheet.conditionalFormatting, active);
    sheet.conditionalFormatting.push(
      createGreaterThanConditionalFormattingRule(
        active,
        threshold,
        styleResult.dxfId,
        nextConditionalFormattingPriority(sheet.conditionalFormatting),
      ),
    );
    this.statusText = `Conditional formatting set at ${toA1(active)}`;
    this.bump();
  }

  clearActiveCellConditionalFormatting(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const before = sheet.conditionalFormatting.length;
    sheet.conditionalFormatting = removeConditionalFormattingForCell(sheet.conditionalFormatting, active);
    this.statusText =
      before === sheet.conditionalFormatting.length
        ? `No conditional formatting at ${toA1(active)}`
        : `Conditional formatting cleared at ${toA1(active)}`;
    this.bump();
  }

  protectActiveSheet(): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    sheet.sheetProtection = {
      attributes: {
        sheet: "1",
        objects: "1",
        scenarios: "1",
      },
    };
    this.statusText = `Protected sheet ${sheet.name}`;
    this.bump();
  }

  unprotectActiveSheet(): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    if (!sheet.sheetProtection) {
      this.statusText = `${sheet.name} is not protected`;
      this.bump();
      return;
    }
    sheet.sheetProtection = null;
    this.statusText = `Unprotected sheet ${sheet.name}`;
    this.bump();
  }

  sortActiveColumn(direction: "asc" | "desc"): void {
    const sheet = getWorksheet(this.workbook, this.selection.active.sheetId);
    const range = this.getUsedRange(sheet);
    if (!range || range.endRow <= range.startRow) {
      this.statusText = "No data to sort";
      this.bump();
      return;
    }

    const sortCol = this.selection.active.col;
    const dataRows = Array.from({ length: range.endRow - range.startRow }, (_value, index) => range.startRow + index + 1);
    const sortedRows = [...dataRows].sort((leftRow, rightRow) => compareSortValues(sheet, leftRow, rightRow, sortCol, direction));
    const edits: CellEdit[] = [];
    sortedRows.forEach((sourceRow, offset) => {
      const targetRow = range.startRow + offset + 1;
      for (let col = range.startCol; col <= range.endCol; col += 1) {
        edits.push({
          address: { sheetId: sheet.id, row: targetRow, col },
          raw: this.getCellRaw({ sheetId: sheet.id, row: sourceRow, col }),
        });
      }
    });

    this.applyCellEdits(edits, `Sort ${direction === "asc" ? "ascending" : "descending"}`);
    sheet.sortState = {
      range,
      column: sortCol,
      direction,
    };
    this.statusText = `Sorted ${toA1({ row: 1, col: sortCol }).replace("1", "")} ${direction === "asc" ? "ascending" : "descending"}`;
    this.bump();
  }

  applyActiveCellNumberFormat(preset: NumberFormatPreset): void {
    this.applyCellNumberFormat(this.selection.active, preset);
  }

  applyActiveCellAlignment(alignment: CellAlignmentDefinition): void {
    this.applyCellAlignment(this.selection.active, alignment, "Aligned");
  }

  toggleActiveCellWrapText(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const record = sheet.cells.get(localCellKey(active.row, active.col));
    const currentStyle = createCellStyleResolver(this.workbook.styles[0]?.sourceXml)(record?.styleId);
    this.applyCellAlignment(active, { wrapText: !currentStyle?.wrapText }, currentStyle?.wrapText ? "Disabled wrap text" : "Enabled wrap text");
  }

  mergeSelectionCenter(): void {
    const range = normalizeRange(this.selection.active, this.selection.anchor);
    const sheet = getWorksheet(this.workbook, range.sheetId);
    if (range.startRow === range.endRow && range.startCol === range.endCol) {
      this.statusText = "Select at least two cells to merge";
      this.bump();
      return;
    }

    sheet.mergedCells = sheet.mergedCells.filter((existing) => !rangesOverlap(existing, range));
    sheet.mergedCells.push(range);
    const anchor = { sheetId: range.sheetId, row: range.startRow, col: range.startCol };
    this.setCellAlignment(anchor, { horizontal: "center", vertical: "middle" });
    this.setSelectionAddress(anchor);
    this.statusText = `Merged and centered ${toA1({ row: range.startRow, col: range.startCol })}:${toA1({ row: range.endRow, col: range.endCol })}`;
    this.bump();
  }

  unmergeActiveCell(): void {
    const active = this.selection.active;
    const sheet = getWorksheet(this.workbook, active.sheetId);
    const before = sheet.mergedCells.length;
    sheet.mergedCells = sheet.mergedCells.filter(
      (range) =>
        !(
          range.sheetId === active.sheetId &&
          active.row >= range.startRow &&
          active.row <= range.endRow &&
          active.col >= range.startCol &&
          active.col <= range.endCol
        ),
    );
    this.statusText = before === sheet.mergedCells.length ? `No merged range at ${toA1(active)}` : `Unmerged range containing ${toA1(active)}`;
    this.bump();
  }

  applyCellNumberFormat(address: CellAddress, preset: NumberFormatPreset): void {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const record = sheet.cells.get(localCellKey(address.row, address.col));
    const result = appendNumberFormatStyle(this.workbook.styles[0]?.sourceXml, record?.styleId, preset);
    if (this.workbook.styles[0]) {
      this.workbook.styles[0].sourceXml = result.sourceXml;
    } else {
      this.workbook.styles.push({ sourceXml: result.sourceXml });
    }

    const signal = this.ensureSignal(address);
    const raw = record?.raw ?? signal.getRaw();
    const value = record?.value ?? signal.get();
    upsertCellRecord(this.workbook, address, raw, value, record?.version ?? signal.version, {
      spillParent: record?.spillParent,
      spillRange: record?.spillRange,
      styleId: result.styleId,
    });
    this.statusText = `Applied ${result.preset.label} format at ${toA1(address)}`;
    this.bump();
  }

  applyCellAlignment(address: CellAddress, alignment: CellAlignmentDefinition, label = "Aligned"): void {
    this.setCellAlignment(address, alignment);
    this.statusText = `${label} ${toA1(address)}`;
    this.bump();
  }

  private setCellAlignment(address: CellAddress, alignment: CellAlignmentDefinition): void {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const record = sheet.cells.get(localCellKey(address.row, address.col));
    const result = appendAlignmentStyle(this.workbook.styles[0]?.sourceXml, record?.styleId, alignment);
    if (this.workbook.styles[0]) {
      this.workbook.styles[0].sourceXml = result.sourceXml;
    } else {
      this.workbook.styles.push({ sourceXml: result.sourceXml });
    }

    const signal = this.ensureSignal(address);
    const raw = record?.raw ?? signal.getRaw();
    const value = record?.value ?? signal.get();
    upsertCellRecord(this.workbook, address, raw, value, record?.version ?? signal.version, {
      spillParent: record?.spillParent,
      spillRange: record?.spillRange,
      styleId: result.styleId,
    });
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

  setCalculationMode(mode: WorkbookModel["calculationSettings"]["mode"]): void {
    this.workbook.calculationSettings.mode = mode;
    if (mode !== "manual") {
      this.recalculateDirty();
    }
    this.statusText = `Calculation mode set to ${mode}`;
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

  private setSelectionAddress(address: CellAddress, extend = false): CellAddress {
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const normalized = {
      sheetId: sheet.id,
      row: clampInt(address.row, 1, EXCEL_MAX_ROWS),
      col: clampInt(address.col, 1, EXCEL_MAX_COLS),
    };
    this.workbook.activeSheetId = sheet.id;
    this.selection = {
      active: normalized,
      anchor: extend && this.selection.anchor.sheetId === sheet.id ? this.selection.anchor : normalized,
      focusMode: "grid",
    };
    this.ensureSelectionVisible(normalized);
    return normalized;
  }

  private collectSearchMatches(query: string, options: SearchOptions): SearchMatch[] {
    const needle = normalizeSearchText(query, options);
    const matches: SearchMatch[] = [];
    for (const sheet of this.workbook.worksheets) {
      for (const record of sheet.cells.values()) {
        if (record.raw === "") {
          continue;
        }
        const haystack = normalizeSearchText(record.raw, options);
        const matched = options.wholeCell ? haystack === needle : haystack.includes(needle);
        if (matched) {
          matches.push({
            address: record.address,
            sheetName: sheet.name,
            a1: toA1(record.address),
            raw: record.raw,
            text: scalarToDisplay(record.value),
          });
        }
      }
    }
    return matches.sort(
      (left, right) =>
        this.workbook.worksheets.findIndex((sheet) => sheet.id === left.address.sheetId) -
          this.workbook.worksheets.findIndex((sheet) => sheet.id === right.address.sheetId) ||
        left.address.row - right.address.row ||
        left.address.col - right.address.col,
    );
  }

  private refreshSearchAfterReplacement(statusText: string): void {
    if (this.search.query) {
      const activeAddress = this.selection.active;
      const matches = this.collectSearchMatches(this.search.query, this.search.options);
      const activeIndex = matches.findIndex((match) => sameAddress(match.address, activeAddress));
      this.search = {
        ...this.search,
        matches,
        activeIndex: activeIndex >= 0 ? activeIndex : matches.length > 0 ? Math.min(this.search.activeIndex, matches.length - 1) : -1,
      };
    }
    this.statusText = statusText;
    this.bump();
  }

  private parseWorkbookCellReference(reference: string): CellAddress {
    const trimmed = reference.trim();
    if (!trimmed) {
      throw new Error("Cell reference is empty");
    }

    const sheetRef = splitSheetReference(trimmed);
    const sheet = sheetRef.sheetName ? this.findWorksheetByName(sheetRef.sheetName) : getWorksheet(this.workbook);
    const address = parseA1Reference(sheetRef.cellRef, sheet.id);
    if (address.row > EXCEL_MAX_ROWS || address.col > EXCEL_MAX_COLS) {
      throw new Error(`Cell reference is outside the worksheet limit: ${reference}`);
    }
    return address;
  }

  private findWorksheetByName(name: string): WorkbookModel["worksheets"][number] {
    const normalized = name.toLocaleLowerCase();
    const sheet = this.workbook.worksheets.find((candidate) => candidate.name.toLocaleLowerCase() === normalized);
    if (!sheet) {
      throw new Error(`Worksheet not found: ${name}`);
    }
    return sheet;
  }

  private findNearestVisibleRow(sheet: WorkbookModel["worksheets"][number], row: number): number {
    for (let next = row + 1; next <= EXCEL_MAX_ROWS; next += 1) {
      if (!isRowHidden(sheet, next)) {
        return next;
      }
    }
    for (let next = row - 1; next >= 1; next -= 1) {
      if (!isRowHidden(sheet, next)) {
        return next;
      }
    }
    return clampInt(row, 1, EXCEL_MAX_ROWS);
  }

  private findNearestVisibleColumn(sheet: WorkbookModel["worksheets"][number], col: number): number {
    for (let next = col + 1; next <= EXCEL_MAX_COLS; next += 1) {
      if (!isColumnHidden(sheet, next)) {
        return next;
      }
    }
    for (let next = col - 1; next >= 1; next -= 1) {
      if (!isColumnHidden(sheet, next)) {
        return next;
      }
    }
    return clampInt(col, 1, EXCEL_MAX_COLS);
  }

  private hiddenRowsAdjacentTo(sheet: WorkbookModel["worksheets"][number], row: number): number[] {
    const filteredRows = this.filteredRows.get(sheet.id) ?? new Set<number>();
    const rows: number[] = [];
    const isLayoutHidden = (candidate: number) => isRowHidden(sheet, candidate) && !filteredRows.has(candidate);
    for (let next = row - 1; next >= 1 && isRowHidden(sheet, next); next -= 1) {
      if (isLayoutHidden(next)) {
        rows.push(next);
      }
    }
    rows.reverse();
    for (let next = row + 1; next <= EXCEL_MAX_ROWS && isRowHidden(sheet, next); next += 1) {
      if (isLayoutHidden(next)) {
        rows.push(next);
      }
    }
    return rows;
  }

  private hiddenColumnsAdjacentTo(sheet: WorkbookModel["worksheets"][number], col: number): number[] {
    const columns: number[] = [];
    for (let next = col - 1; next >= 1 && isColumnHidden(sheet, next); next -= 1) {
      columns.push(next);
    }
    columns.reverse();
    for (let next = col + 1; next <= EXCEL_MAX_COLS && isColumnHidden(sheet, next); next += 1) {
      columns.push(next);
    }
    return columns;
  }

  private getUsedRange(sheet: WorkbookModel["worksheets"][number]): CellRange | null {
    const occupied = [...sheet.cells.values()].filter((record) => record.raw !== "");
    if (occupied.length === 0) {
      return null;
    }
    return {
      sheetId: sheet.id,
      startRow: Math.min(...occupied.map((record) => record.address.row)),
      startCol: Math.min(...occupied.map((record) => record.address.col)),
      endRow: Math.max(...occupied.map((record) => record.address.row)),
      endCol: Math.max(...occupied.map((record) => record.address.col)),
    };
  }

  private clearFilterRows(sheet: WorkbookModel["worksheets"][number]): void {
    const rows = this.filteredRows.get(sheet.id);
    if (!rows) {
      return;
    }
    for (const row of rows) {
      sheet.hiddenRows.delete(row);
    }
    this.filteredRows.delete(sheet.id);
  }

  private shiftRowMetadata(sheet: WorkbookModel["worksheets"][number], startRow: number, delta: 1 | -1): void {
    const nextMetadata = new Map<number, RowMetadata>();
    for (const [row, metadata] of sheet.rowMetadata) {
      const nextRow = row >= startRow ? row + delta : row;
      if (nextRow >= 1 && nextRow <= EXCEL_MAX_ROWS) {
        nextMetadata.set(nextRow, metadata);
      }
    }
    sheet.rowMetadata = nextMetadata;
    sheet.hiddenRows = new Set(
      [...sheet.hiddenRows]
        .map((row) => (row >= startRow ? row + delta : row))
        .filter((row) => row >= 1 && row <= EXCEL_MAX_ROWS),
    );
  }

  private shiftColumnMetadata(sheet: WorkbookModel["worksheets"][number], startCol: number, delta: 1 | -1): void {
    const nextMetadata = new Map<number, ColumnMetadata>();
    for (const [col, metadata] of sheet.columnMetadata) {
      const nextCol = col >= startCol ? col + delta : col;
      if (nextCol >= 1 && nextCol <= EXCEL_MAX_COLS) {
        nextMetadata.set(nextCol, metadata);
      }
    }
    sheet.columnMetadata = nextMetadata;
    sheet.hiddenColumns = new Set(
      [...sheet.hiddenColumns]
        .map((col) => (col >= startCol ? col + delta : col))
        .filter((col) => col >= 1 && col <= EXCEL_MAX_COLS),
    );
  }

  private shiftRowsInSheetStructures(sheet: WorkbookModel["worksheets"][number], startRow: number, delta: 1 | -1): void {
    for (const comment of sheet.comments) {
      if (comment.address.row >= startRow) {
        comment.address = { ...comment.address, row: clampInt(comment.address.row + delta, 1, EXCEL_MAX_ROWS) };
      }
    }
    sheet.comments = sheet.comments.filter((comment) => comment.address.row >= 1 && comment.address.row <= EXCEL_MAX_ROWS);
    sheet.mergedCells = sheet.mergedCells
      .map((range) => shiftRangeRows(range, startRow, delta))
      .filter((range) => range.startRow <= range.endRow);
    sheet.autoFilters = sheet.autoFilters.map((filter) => ({ ...filter, range: shiftRangeRows(filter.range, startRow, delta) }));
    sheet.tables = sheet.tables.map((table) => ({ ...table, range: shiftRangeRows(table.range, startRow, delta) }));
  }

  private shiftColumnsInSheetStructures(sheet: WorkbookModel["worksheets"][number], startCol: number, delta: 1 | -1): void {
    for (const comment of sheet.comments) {
      if (comment.address.col >= startCol) {
        comment.address = { ...comment.address, col: clampInt(comment.address.col + delta, 1, EXCEL_MAX_COLS) };
      }
    }
    sheet.comments = sheet.comments.filter((comment) => comment.address.col >= 1 && comment.address.col <= EXCEL_MAX_COLS);
    sheet.mergedCells = sheet.mergedCells
      .map((range) => shiftRangeColumns(range, startCol, delta))
      .filter((range) => range.startCol <= range.endCol);
    sheet.autoFilters = sheet.autoFilters.map((filter) => ({ ...filter, range: shiftRangeColumns(filter.range, startCol, delta) }));
    sheet.tables = sheet.tables.map((table) => ({ ...table, range: shiftRangeColumns(table.range, startCol, delta) }));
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
    metadata: Partial<Pick<CellRecord, "spillParent" | "spillRange" | "styleId">> = {},
  ): { signalValue: FormulaValue } {
    const existing = getCellRecord(this.workbook, address);
    const preservedMetadata = {
      ...(existing?.styleId ? { styleId: existing.styleId } : {}),
      ...metadata,
    };
    this.clearSpillForAnchor(address);

    if (!Array.isArray(value)) {
      upsertCellRecord(this.workbook, address, raw, value, version, preservedMetadata);
      return { signalValue: value };
    }

    const array = normalizeFormulaArray(value);
    if (array.length === 0 || array[0]?.length === 0) {
      const error = excelError("#CALC!", "Dynamic array formula returned an empty array");
      upsertCellRecord(this.workbook, address, raw, error, version, preservedMetadata);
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
      upsertCellRecord(this.workbook, address, raw, error, version, preservedMetadata);
      return { signalValue: error };
    }

    const anchorMetadata = array.length > 1 || array[0].length > 1 ? { ...preservedMetadata, spillRange } : preservedMetadata;
    upsertCellRecord(this.workbook, address, raw, array[0][0] ?? null, version, anchorMetadata);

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
          const record = getCellRecord(this.workbook, signal.address);
          signal.set(circular, { id: crypto.randomUUID(), source: "system" });
          upsertCellRecord(this.workbook, signal.address, signal.getRaw(), circular, signal.version, {
            styleId: record?.styleId,
          });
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
    const sheet = getWorksheet(this.workbook, address.sheetId);
    const zoom = this.viewport.zoom;
    const frozenHeight = panePixelSize(sheet, "row", sheet.panes.frozenRows, zoom);
    const frozenWidth = panePixelSize(sheet, "col", sheet.panes.frozenCols, zoom);
    const visibleRows = Math.max(1, Math.floor((this.viewport.height - HEADER_HEIGHT - frozenHeight) / (DEFAULT_ROW_HEIGHT * zoom)));
    const visibleCols = Math.max(1, Math.floor((this.viewport.width - HEADER_WIDTH - frozenWidth) / (DEFAULT_COL_WIDTH * zoom)));
    let row = this.viewport.row;
    let col = this.viewport.col;
    const scrollRow = Math.max(row, sheet.panes.frozenRows + 1);
    const scrollCol = Math.max(col, sheet.panes.frozenCols + 1);
    if (address.row <= sheet.panes.frozenRows) {
      row = this.viewport.row;
    } else if (address.row < scrollRow) {
      row = address.row;
    } else if (address.row >= scrollRow + visibleRows) {
      row = Math.max(1, address.row - visibleRows + 1);
    }
    if (address.col <= sheet.panes.frozenCols) {
      col = this.viewport.col;
    } else if (address.col < scrollCol) {
      col = address.col;
    } else if (address.col >= scrollCol + visibleCols) {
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

function rangesOverlap(left: CellRange, right: CellRange): boolean {
  return (
    left.sheetId === right.sheetId &&
    left.startRow <= right.endRow &&
    left.endRow >= right.startRow &&
    left.startCol <= right.endCol &&
    left.endCol >= right.startCol
  );
}

function pageSetupSnapshot(sheet: WorkbookModel["worksheets"][number]): WorkbookSnapshot["pageSetup"] {
  return {
    orientation: sheet.pageSetup.pageSetup.orientation === "landscape" ? "landscape" : "portrait",
    paperSize: sheet.pageSetup.pageSetup.paperSize === "9" ? "a4" : "letter",
    margins: marginsPresetName(sheet.pageSetup.pageMargins),
    printGridLines: truthyXml(sheet.pageSetup.printOptions.gridLines),
  };
}

function marginsPresetAttributes(preset: "normal" | "narrow" | "wide"): Record<string, string> {
  if (preset === "narrow") {
    return { left: "0.25", right: "0.25", top: "0.75", bottom: "0.75", header: "0.3", footer: "0.3" };
  }
  if (preset === "wide") {
    return { left: "1", right: "1", top: "1", bottom: "1", header: "0.5", footer: "0.5" };
  }
  return { left: "0.7", right: "0.7", top: "0.75", bottom: "0.75", header: "0.3", footer: "0.3" };
}

function marginsPresetName(attributes: Record<string, string>): "normal" | "narrow" | "wide" | "custom" {
  for (const preset of ["normal", "narrow", "wide"] as const) {
    if (sameAttributes(attributes, marginsPresetAttributes(preset))) {
      return preset;
    }
  }
  return Object.keys(attributes).length === 0 ? "normal" : "custom";
}

function sameAttributes(left: Record<string, string>, right: Record<string, string>): boolean {
  const leftEntries = Object.entries(left).filter(([, value]) => value !== "");
  const rightEntries = Object.entries(right).filter(([, value]) => value !== "");
  return leftEntries.length === rightEntries.length && rightEntries.every(([key, value]) => left[key] === value);
}

function truthyXml(value: string | undefined): boolean {
  return value === "1" || value === "true";
}

function normalizeSearchText(value: string, options: SearchOptions): string {
  return options.matchCase ? value : value.toLocaleLowerCase();
}

function replaceText(value: string, query: string, replacement: string, options: SearchOptions, replaceAll: boolean): string {
  if (!query) {
    return value;
  }
  const source = normalizeSearchText(value, options);
  const needle = normalizeSearchText(query, options);
  if (options.wholeCell && source !== needle) {
    return value;
  }

  let cursor = 0;
  let next = "";
  let replaced = false;
  while (cursor < value.length) {
    const index = source.indexOf(needle, cursor);
    if (index < 0 || (!replaceAll && replaced)) {
      next += value.slice(cursor);
      break;
    }
    next += value.slice(cursor, index);
    next += replacement;
    cursor = index + query.length;
    replaced = true;
  }
  return replaced ? next : value;
}

function compareSortValues(sheet: WorkbookModel["worksheets"][number], leftRow: number, rightRow: number, col: number, direction: "asc" | "desc"): number {
  const left = sortValue(sheet, leftRow, col);
  const right = sortValue(sheet, rightRow, col);
  if (left.blank && right.blank) {
    return leftRow - rightRow;
  }
  if (left.blank) {
    return 1;
  }
  if (right.blank) {
    return -1;
  }

  const leftNumeric = left.numeric;
  const rightNumeric = right.numeric;
  const bothNumeric = typeof leftNumeric === "number" && typeof rightNumeric === "number";
  const comparison = bothNumeric ? leftNumeric - rightNumeric : left.text.localeCompare(right.text, undefined, { numeric: true, sensitivity: "base" });
  return direction === "asc" ? comparison || leftRow - rightRow : -comparison || leftRow - rightRow;
}

function sortValue(sheet: WorkbookModel["worksheets"][number], row: number, col: number): { blank: boolean; text: string; numeric?: number } {
  const record = sheet.cells.get(localCellKey(row, col));
  const text = scalarToDisplay(record?.value ?? null).trim();
  const raw = (record?.raw ?? "").trim();
  const value = text || raw;
  const numeric = Number(value);
  return {
    blank: value === "",
    text: value,
    numeric: Number.isFinite(numeric) && value !== "" ? numeric : undefined,
  };
}

function shiftRangeRows(range: CellRange, startRow: number, delta: 1 | -1): CellRange {
  const start = range.startRow >= startRow ? range.startRow + delta : range.startRow;
  const end = range.endRow >= startRow ? range.endRow + delta : range.endRow;
  return {
    ...range,
    startRow: clampInt(start, 1, EXCEL_MAX_ROWS),
    endRow: clampInt(end, 1, EXCEL_MAX_ROWS),
  };
}

function shiftRangeColumns(range: CellRange, startCol: number, delta: 1 | -1): CellRange {
  const start = range.startCol >= startCol ? range.startCol + delta : range.startCol;
  const end = range.endCol >= startCol ? range.endCol + delta : range.endCol;
  return {
    ...range,
    startCol: clampInt(start, 1, EXCEL_MAX_COLS),
    endCol: clampInt(end, 1, EXCEL_MAX_COLS),
  };
}

function splitSheetReference(reference: string): { sheetName?: string; cellRef: string } {
  const quoted = /^'((?:[^']|'')+)'!(.+)$/.exec(reference);
  if (quoted) {
    return {
      sheetName: quoted[1].replace(/''/g, "'"),
      cellRef: quoted[2],
    };
  }
  const bang = reference.indexOf("!");
  if (bang >= 0) {
    return {
      sheetName: reference.slice(0, bang),
      cellRef: reference.slice(bang + 1),
    };
  }
  return { cellRef: reference };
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

function buildVisibleRows(
  sheet: WorkbookModel["worksheets"][number],
  startRow: number,
  viewportHeight: number,
  zoom: number,
  frozenRows: number,
): RowLayout[] {
  const rows: RowLayout[] = [];
  let y = HEADER_HEIGHT;
  const limit = viewportHeight + DEFAULT_ROW_HEIGHT * zoom * BUFFER_ROWS;
  const frozenLayoutLimit = Math.max(0, Math.ceil((viewportHeight - HEADER_HEIGHT) / Math.max(4, 4 * zoom)) + BUFFER_ROWS);
  for (let row = 1, rendered = 0; row <= frozenRows && row <= EXCEL_MAX_ROWS && y < limit && rendered < frozenLayoutLimit; row += 1) {
    if (!isRowHidden(sheet, row)) {
      const height = rowHeight(sheet, row, zoom);
      rows.push({ row, y, height });
      y += height;
      rendered += 1;
    }
  }

  let row = Math.max(startRow, frozenRows + 1);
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

function buildVisibleColumns(
  sheet: WorkbookModel["worksheets"][number],
  startCol: number,
  viewportWidth: number,
  zoom: number,
  frozenCols: number,
): ColumnLayout[] {
  const columns: ColumnLayout[] = [];
  let x = HEADER_WIDTH;
  const limit = viewportWidth + DEFAULT_COL_WIDTH * zoom * BUFFER_COLS;
  const frozenLayoutLimit = Math.max(0, Math.ceil((viewportWidth - HEADER_WIDTH) / Math.max(8, 8 * zoom)) + BUFFER_COLS);
  for (let col = 1, rendered = 0; col <= frozenCols && col <= EXCEL_MAX_COLS && x < limit && rendered < frozenLayoutLimit; col += 1) {
    if (!isColumnHidden(sheet, col)) {
      const width = columnWidth(sheet, col, zoom);
      columns.push({ col, x, width });
      x += width;
      rendered += 1;
    }
  }

  let col = Math.max(startCol, frozenCols + 1);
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
