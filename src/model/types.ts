export const EXCEL_MAX_ROWS = 1_048_576;
export const EXCEL_MAX_COLS = 16_384;

export type CellAddress = {
  sheetId: string;
  row: number;
  col: number;
};

export type CellRange = {
  sheetId: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
};

export type ExcelErrorCode =
  | "#DIV/0!"
  | "#N/A"
  | "#VALUE!"
  | "#REF!"
  | "#NAME?"
  | "#NUM!"
  | "#NULL!"
  | "#SPILL!"
  | "#CALC!";

export type FormulaError = {
  kind: "error";
  code: ExcelErrorCode;
  message?: string;
};

export type FormulaScalar = number | string | boolean | null | FormulaError;
export type FormulaArray = FormulaScalar[][];
export type FormulaValue = FormulaScalar | FormulaArray;
export type CellValue = FormulaValue;

export type DirtyReason = "edit" | "dependency" | "volatile" | "file-load" | "macro";

export type CellListener = (address: CellAddress) => void;

export type WorkbookTransaction = {
  id: string;
  source: "user" | "file" | "macro" | "system";
};

export type CalculationContext = {
  workbook: WorkbookModel;
  formulaAddress?: CellAddress;
  getCellValue(address: CellAddress): FormulaValue;
  getRangeValues(range: CellRange): FormulaScalar[][];
};

export type CalculationResult = {
  value: FormulaValue;
  dependencies: CellAddress[];
  volatile: boolean;
  error?: FormulaError;
};

export type CellSignal<T = CellValue> = {
  readonly address: CellAddress;
  readonly version: number;
  get(): T;
  set(value: T, tx: WorkbookTransaction): void;
  subscribe(listener: CellListener): () => void;
  dependencies(): Iterable<CellAddress>;
  dependents(): Iterable<CellAddress>;
  markDirty(reason: DirtyReason): void;
  recompute(ctx: CalculationContext): CalculationResult;
};

export type CellRecord = {
  address: CellAddress;
  raw: string;
  value: FormulaValue;
  formula?: string;
  styleId?: string;
  spillParent?: CellAddress;
  spillRange?: CellRange;
  version: number;
};

export type RowMetadata = {
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
};

export type ColumnMetadata = {
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
};

export type MergedCell = CellRange;

export type AutoFilter = {
  range: CellRange;
};

export type DataValidationRule = {
  ranges: CellRange[];
  attributes: Record<string, string>;
  formula1?: string;
  formula2?: string;
};

export type ConditionalFormattingRule = {
  ranges: CellRange[];
  attributes: Record<string, string>;
  rulesXml: string[];
};

export type TableColumn = {
  id: number;
  name: string;
};

export type WorksheetTable = {
  id: number;
  name: string;
  displayName: string;
  range: CellRange;
  headerRowCount: number;
  totalsRowShown: boolean;
  columns: TableColumn[];
};

export type CellComment = {
  id: string;
  address: CellAddress;
  author: string;
  text: string;
  createdAt: string;
  updatedAt: string;
  kind: "note" | "threaded";
};

export type WorksheetModel = {
  id: string;
  name: string;
  cells: Map<string, CellRecord>;
  rowMetadata: Map<number, RowMetadata>;
  columnMetadata: Map<number, ColumnMetadata>;
  mergedCells: MergedCell[];
  conditionalFormatting: ConditionalFormattingRule[];
  dataValidation: DataValidationRule[];
  tables: WorksheetTable[];
  autoFilters: AutoFilter[];
  sortState: unknown | null;
  sheetViews: unknown[];
  panes: {
    frozenRows: number;
    frozenCols: number;
  };
  sheetProtection: OpenXmlProtection | null;
  hiddenRows: Set<number>;
  hiddenColumns: Set<number>;
  drawings: unknown[];
  comments: CellComment[];
  preservedRelationships: OpenXmlRelationship[];
  pageSetup: WorksheetPageSetup;
};

export type OpenXmlRelationship = {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
};

export type WorkbookStyleSheet = {
  sourceXml: string;
};

export type OpenXmlProtection = {
  attributes: Record<string, string>;
};

export type WorksheetPageSetup = {
  printOptions: Record<string, string>;
  pageMargins: Record<string, string>;
  pageSetup: Record<string, string>;
};

export type DefinedNameTarget = CellRange | string;

export type WorkbookModel = {
  metadata: {
    name: string;
    createdAt: string;
    modifiedAt: string;
    dateSystem: "1900" | "1904";
  };
  worksheets: WorksheetModel[];
  activeSheetId: string;
  definedNames: Map<string, DefinedNameTarget>;
  sheetDefinedNames: Map<string, Map<string, DefinedNameTarget>>;
  sharedStrings: string[];
  styles: WorkbookStyleSheet[];
  themes: unknown[];
  calculationSettings: {
    mode: "automatic" | "manual" | "sheet" | "range";
    iterative: boolean;
    maxIterations: number;
  };
  externalLinks: unknown[];
  workbookProtection: OpenXmlProtection | null;
  preservedUnknownParts: Map<string, Uint8Array | string>;
  preservedContentTypes: Map<string, string>;
  preservedDefaultContentTypes: Map<string, string>;
  preservedWorkbookRelationships: OpenXmlRelationship[];
  preservedPackageRelationships: OpenXmlRelationship[];
  macroEnabled: boolean;
  fileHandleName?: string;
};

export function excelError(code: ExcelErrorCode, message?: string): FormulaError {
  return { kind: "error", code, message };
}

export function isFormulaError(value: FormulaValue): value is FormulaError {
  return Boolean(value && typeof value === "object" && !Array.isArray(value) && "kind" in value && value.kind === "error");
}

export function scalarToDisplay(value: FormulaValue): string {
  if (Array.isArray(value)) {
    return value.map((row) => row.map(scalarToDisplay).join("\t")).join("\n");
  }
  if (isFormulaError(value)) {
    return value.code;
  }
  if (value === null) {
    return "";
  }
  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }
  return String(value);
}
