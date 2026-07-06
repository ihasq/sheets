import { localCellKey } from "./addresses";
import type { CellAddress, CellRecord, FormulaValue, WorkbookModel, WorksheetModel } from "./types";

export function createWorksheet(id: string, name: string): WorksheetModel {
  return {
    id,
    name,
    cells: new Map(),
    rowMetadata: new Map(),
    columnMetadata: new Map(),
    mergedCells: [],
    conditionalFormatting: [],
    dataValidation: [],
    tables: [],
    autoFilters: [],
    sortState: null,
    sheetViews: [],
    panes: {
      frozenRows: 0,
      frozenCols: 0,
    },
    sheetProtection: null,
    hiddenRows: new Set(),
    hiddenColumns: new Set(),
    drawings: [],
    comments: [],
    preservedRelationships: [],
    pageSetup: {
      printOptions: {},
      pageMargins: {},
      pageSetup: {},
    },
  };
}

export function createWorkbook(name = "Book1"): WorkbookModel {
  const sheet = createWorksheet("sheet-1", "Sheet1");
  const now = new Date().toISOString();

  return {
    metadata: {
      name,
      createdAt: now,
      modifiedAt: now,
      dateSystem: "1900",
    },
    worksheets: [sheet],
    activeSheetId: sheet.id,
    definedNames: new Map(),
    sheetDefinedNames: new Map(),
    sharedStrings: [],
    styles: [],
    themes: [],
    calculationSettings: {
      mode: "automatic",
      iterative: false,
      maxIterations: 100,
    },
    externalLinks: [],
    workbookProtection: null,
    preservedUnknownParts: new Map(),
    preservedContentTypes: new Map(),
    preservedDefaultContentTypes: new Map(),
    preservedWorkbookRelationships: [],
    preservedPackageRelationships: [],
    macroEnabled: false,
  };
}

export function getWorksheet(workbook: WorkbookModel, sheetId = workbook.activeSheetId): WorksheetModel {
  const sheet = workbook.worksheets.find((candidate) => candidate.id === sheetId);
  if (!sheet) {
    throw new Error(`Worksheet not found: ${sheetId}`);
  }
  return sheet;
}

export function getCellRecord(workbook: WorkbookModel, address: CellAddress): CellRecord | undefined {
  return getWorksheet(workbook, address.sheetId).cells.get(localCellKey(address.row, address.col));
}

export function upsertCellRecord(
  workbook: WorkbookModel,
  address: CellAddress,
  raw: string,
  value: FormulaValue,
  version: number,
  metadata: Partial<Pick<CellRecord, "spillParent" | "spillRange" | "styleId">> = {},
): CellRecord {
  const sheet = getWorksheet(workbook, address.sheetId);
  const formula = raw.startsWith("=") ? raw.slice(1) : undefined;
  const record: CellRecord = {
    address,
    raw,
    value,
    formula,
    version,
    ...metadata,
  };
  sheet.cells.set(localCellKey(address.row, address.col), record);
  workbook.metadata.modifiedAt = new Date().toISOString();
  return record;
}

export function cloneWorkbookMetadata(workbook: WorkbookModel): Pick<WorkbookModel, "metadata" | "activeSheetId"> {
  return {
    metadata: { ...workbook.metadata },
    activeSheetId: workbook.activeSheetId,
  };
}
