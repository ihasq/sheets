import JSZip from "jszip";
import { columnNameToNumber, columnNumberToName, normalizeRange, parseA1Reference, toA1 } from "../model/addresses";
import {
  scalarToDisplay,
  type CellComment,
  type CellRecord,
  type CellRange,
  type ConditionalFormattingRule,
  type DataValidationRule,
  type FormulaValue,
  type OpenXmlRelationship,
  type OpenXmlProtection,
  type TableColumn,
  type WorkbookModel,
  type WorksheetModel,
  type WorksheetTable,
} from "../model/types";
import { createWorkbook, createWorksheet, getWorksheet, upsertCellRecord } from "../model/workbook";

type ParsedCell = {
  row: number;
  col: number;
  raw: string;
  value: FormulaValue;
  styleId?: string;
};

const COMMENTS_RELATIONSHIP_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const TABLE_RELATIONSHIP_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

export async function workbookFromXlsx(buffer: ArrayBuffer, fileName = "Workbook.xlsx"): Promise<WorkbookModel> {
  const zip = await JSZip.loadAsync(buffer);
  const workbookXml = await readText(zip, "xl/workbook.xml");
  const workbookRelsXml = await readText(zip, "xl/_rels/workbook.xml.rels");
  const packageRelsXml = await maybeReadText(zip, "_rels/.rels");
  const contentTypesXml = await readText(zip, "[Content_Types].xml");
  const sharedStringsXml = await maybeReadText(zip, "xl/sharedStrings.xml");
  const styleSheetXml = await maybeReadText(zip, "xl/styles.xml");
  const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];
  const sheetInfos = parseWorkbookSheets(workbookXml, workbookRelsXml);
  const workbook = createWorkbook(fileName.replace(/\.(xlsx|xlsm)$/i, ""));
  workbook.sharedStrings = sharedStrings;
  workbook.styles = styleSheetXml ? [{ sourceXml: styleSheetXml }] : [];
  workbook.macroEnabled = /\.xlsm$/i.test(fileName);
  workbook.worksheets.length = 0;
  const generatedExtraPaths: string[] = [];

  for (const [index, info] of sheetInfos.entries()) {
    const sheetId = `sheet-${index + 1}`;
    const sheet = createWorksheet(sheetId, info.name);
    const sheetXml = await readText(zip, info.path);
    const sheetRelsPath = worksheetRelsPath(info.path);
    const sheetRelsXml = await maybeReadText(zip, sheetRelsPath);
    const sheetRelationships = sheetRelsXml ? parseRelationships(sheetRelsXml) : [];
    applySheetMetadata(sheetXml, sheet);
    sheet.preservedRelationships = sheetRelationships.filter((relationship) => !isGeneratedWorksheetRelationship(relationship));
    if (sheetRelationships.length > 0) {
      generatedExtraPaths.push(sheetRelsPath);
    }
    for (const relationship of sheetRelationships) {
      if (isCommentsRelationship(relationship)) {
        const commentsPath = resolveRelationshipTarget(info.path, relationship.target);
        const commentsXml = await maybeReadText(zip, commentsPath);
        if (commentsXml) {
          sheet.comments.push(...parseCommentsXml(commentsXml, sheetId));
          generatedExtraPaths.push(commentsPath);
        }
      }
      if (isTableRelationship(relationship)) {
        const tablePath = resolveRelationshipTarget(info.path, relationship.target);
        const tableXml = await maybeReadText(zip, tablePath);
        if (tableXml) {
          sheet.tables.push(parseTableXml(tableXml, sheetId));
          generatedExtraPaths.push(tablePath);
        }
      }
    }
    for (const parsed of parseSheetCells(sheetXml, sharedStrings, sheetId)) {
      upsertCellRecord(
        { ...workbook, worksheets: [sheet] },
        { sheetId, row: parsed.row, col: parsed.col },
        parsed.raw,
        parsed.value,
        1,
        { styleId: parsed.styleId },
      );
    }
    workbook.worksheets.push(sheet);
  }

  if (workbook.worksheets.length === 0) {
    workbook.worksheets.push(getWorksheet(createWorkbook(), "sheet-1"));
  }
  applyWorkbookSettings(workbookXml, workbook);
  applyDefinedNames(workbookXml, workbook);
  workbook.activeSheetId = workbook.worksheets[0].id;
  workbook.fileHandleName = fileName;
  await preserveUnsupportedParts(zip, workbook, {
    contentTypesXml,
    workbookRelsXml,
    packageRelsXml: packageRelsXml ?? "",
    generatedWorksheetPaths: sheetInfos.map((info) => info.path),
    generatedExtraPaths,
  });
  workbook.macroEnabled ||= workbook.preservedUnknownParts.has("xl/vbaProject.bin");
  return workbook;
}

export async function workbookToXlsx(workbook: WorkbookModel): Promise<Blob> {
  const zip = new JSZip();
  const sharedStrings: string[] = [];
  const sharedStringIndex = new Map<string, number>();
  const generatedPaths = generatedOpenXmlPaths(workbook);

  function internSharedString(value: string): number {
    let index = sharedStringIndex.get(value);
    if (index === undefined) {
      index = sharedStrings.length;
      sharedStrings.push(value);
      sharedStringIndex.set(value, index);
    }
    return index;
  }

  for (const [path, data] of workbook.preservedUnknownParts) {
    if (!generatedPaths.has(path)) {
      zip.file(path, data);
    }
  }

  zip.file("[Content_Types].xml", contentTypesXml(workbook));
  zip.folder("_rels")?.file(".rels", packageRelsXml(workbook));
  zip.folder("docProps")?.file("core.xml", corePropsXml(workbook));
  const xl = zip.folder("xl");
  xl?.file("workbook.xml", workbookXml(workbook));
  xl?.folder("_rels")?.file("workbook.xml.rels", workbookRelsXml(workbook));
  xl?.file("styles.xml", stylesXml(workbook));

  const worksheets = xl?.folder("worksheets");
  const worksheetRels = worksheets?.folder("_rels");
  for (const [index, sheet] of workbook.worksheets.entries()) {
    worksheets?.file(`sheet${index + 1}.xml`, sheetXml(sheet, buildRows(sheet, internSharedString)));
    if (sheet.comments.length > 0) {
      xl?.file(`comments${index + 1}.xml`, commentsXml(sheet));
    }
    for (const [tableIndex, table] of sheet.tables.entries()) {
      xl?.folder("tables")?.file(`table${index + 1}_${tableIndex + 1}.xml`, tableXml(table));
    }
    const relsXml = worksheetRelsXml(sheet, index + 1);
    if (relsXml) {
      worksheetRels?.file(`sheet${index + 1}.xml.rels`, relsXml);
    }
  }

  xl?.file("sharedStrings.xml", sharedStringsXml(sharedStrings));
  const buffer = await zip.generateAsync({
    type: "arraybuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  return new Blob([buffer], {
    type: workbook.macroEnabled
      ? "application/vnd.ms-excel.sheet.macroEnabled.12"
      : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

function parseWorkbookSheets(workbookXml: string, relsXml: string): { name: string; path: string }[] {
  const workbookDoc = parseXml(workbookXml);
  const relsDoc = parseXml(relsXml);
  const rels = new Map<string, string>();
  for (const rel of elements(relsDoc, "Relationship")) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) {
      rels.set(id, target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^xl\//, "")}`);
    }
  }
  return elements(workbookDoc, "sheet").map((sheet, index) => {
    const relId = sheet.getAttribute("r:id") ?? sheet.getAttribute("id") ?? "";
    return {
      name: sheet.getAttribute("name") ?? `Sheet${index + 1}`,
      path: rels.get(relId) ?? `xl/worksheets/sheet${index + 1}.xml`,
    };
  });
}

function parseSheetCells(sheetXml: string, sharedStrings: string[], sheetId: string): ParsedCell[] {
  const doc = parseXml(sheetXml);
  const cells: ParsedCell[] = [];
  for (const cell of elements(doc, "c")) {
    const ref = cell.getAttribute("r");
    if (!ref) {
      continue;
    }
    const address = parseCellRef(ref);
    const type = cell.getAttribute("t");
    const styleId = cell.getAttribute("s") ?? undefined;
    const formula = firstText(cell, "f");
    const valueText = firstText(cell, "v");
    const inlineText = firstText(cell, "t");
    let value: FormulaValue = null;
    let raw = "";

    if (formula) {
      raw = `=${formula}`;
      value = valueText ? parseNumericOrText(valueText) : raw;
    } else if (type === "s") {
      value = sharedStrings[Number(valueText)] ?? "";
      raw = String(value);
    } else if (type === "inlineStr") {
      value = inlineText ?? "";
      raw = String(value);
    } else if (type === "b") {
      value = valueText === "1";
      raw = value ? "TRUE" : "FALSE";
    } else if (valueText !== "") {
      value = parseNumericOrText(valueText);
      raw = String(value);
    }

    cells.push({
      row: address.row,
      col: address.col,
      raw,
      value,
      styleId,
    });
    void sheetId;
  }
  return cells;
}

function parseSharedStrings(xml: string): string[] {
  const doc = parseXml(xml);
  return elements(doc, "si").map((item) => elements(item, "t").map((node) => node.textContent ?? "").join(""));
}

function applyWorkbookSettings(workbookXml: string, workbook: WorkbookModel): void {
  const doc = parseXml(workbookXml);
  const workbookPr = elements(doc, "workbookPr")[0];
  if (workbookPr) {
    const date1904 = workbookPr.getAttribute("date1904");
    workbook.metadata.dateSystem = date1904 === "1" || date1904 === "true" ? "1904" : "1900";
  }

  const calcPr = elements(doc, "calcPr")[0];
  if (!calcPr) {
    return;
  }
  const calcMode = calcPr.getAttribute("calcMode");
  workbook.calculationSettings.mode = calcMode === "manual" ? "manual" : "automatic";
  const iterative = calcPr.getAttribute("iterate");
  workbook.calculationSettings.iterative = iterative === "1" || iterative === "true";
  const maxIterations = Number(calcPr.getAttribute("iterateCount") ?? "");
  if (Number.isFinite(maxIterations) && maxIterations > 0) {
    workbook.calculationSettings.maxIterations = Math.trunc(maxIterations);
  }

  const workbookProtection = elements(doc, "workbookProtection")[0];
  workbook.workbookProtection = workbookProtection ? { attributes: elementAttributes(workbookProtection) } : null;
}

function applyDefinedNames(workbookXml: string, workbook: WorkbookModel): void {
  const doc = parseXml(workbookXml);
  for (const definedName of elements(doc, "definedName")) {
    const name = definedName.getAttribute("name");
    if (!name) {
      continue;
    }
    const text = (definedName.textContent ?? "").trim();
    const target = parseDefinedNameTarget(text, workbook);
    const localSheetId = definedName.getAttribute("localSheetId");
    if (localSheetId !== null) {
      const sheet = workbook.worksheets[Number(localSheetId)];
      if (sheet) {
        const names = workbook.sheetDefinedNames.get(sheet.id) ?? new Map();
        names.set(name, target);
        workbook.sheetDefinedNames.set(sheet.id, names);
      }
      continue;
    }
    workbook.definedNames.set(name, target);
  }
}

function parseDefinedNameTarget(text: string, workbook: WorkbookModel): CellRange | string {
  const range = parseDefinedNameRange(text, workbook);
  if (range) {
    return range;
  }
  if (!text) {
    return "";
  }
  return text.startsWith("=") ? text : `=${text}`;
}

function parseDefinedNameRange(text: string, workbook: WorkbookModel): CellRange | null {
  const qualified = splitSheetQualifiedReference(text);
  if (!qualified) {
    return null;
  }
  const sheet = workbook.worksheets.find((candidate) => candidate.name === qualified.sheetName || candidate.id === qualified.sheetName);
  if (!sheet) {
    return null;
  }
  try {
    return parseCellRangeRef(qualified.ref, sheet.id);
  } catch {
    return null;
  }
}

function splitSheetQualifiedReference(text: string): { sheetName: string; ref: string } | null {
  const trimmed = text.trim();
  if (trimmed.startsWith("'")) {
    let sheetName = "";
    for (let index = 1; index < trimmed.length; index += 1) {
      const char = trimmed[index];
      if (char === "'" && trimmed[index + 1] === "'") {
        sheetName += "'";
        index += 1;
        continue;
      }
      if (char === "'") {
        if (trimmed[index + 1] !== "!") {
          return null;
        }
        return { sheetName, ref: trimmed.slice(index + 2) };
      }
      sheetName += char;
    }
    return null;
  }
  const separator = trimmed.indexOf("!");
  if (separator <= 0) {
    return null;
  }
  const sheetName = trimmed.slice(0, separator);
  if (sheetName.includes(":")) {
    return null;
  }
  return { sheetName, ref: trimmed.slice(separator + 1) };
}

function parseCommentsXml(xml: string, sheetId: string): CellComment[] {
  const doc = parseXml(xml);
  const authors = elements(doc, "author").map((author) => author.textContent ?? "User");
  const now = new Date().toISOString();
  return elements(doc, "comment").flatMap((comment) => {
    const ref = comment.getAttribute("ref");
    if (!ref) {
      return [];
    }
    const authorId = Number(comment.getAttribute("authorId") ?? "0");
    const textRoot = elements(comment, "text")[0] ?? comment;
    const textRuns = elements(textRoot, "t");
    const text = textRuns.length > 0 ? textRuns.map((node) => node.textContent ?? "").join("") : textRoot.textContent ?? "";
    return [
      {
        id: `openxml-${sheetId}-${ref}`,
        address: parseA1Reference(ref, sheetId),
        author: authors[authorId] ?? "User",
        text,
        createdAt: now,
        updatedAt: now,
        kind: "note" as const,
      },
    ];
  });
}

function parseTableXml(xml: string, sheetId: string): WorksheetTable {
  const doc = parseXml(xml);
  const table = elements(doc, "table")[0];
  if (!table) {
    throw new Error("Missing table element");
  }
  const ref = table.getAttribute("ref") ?? "A1";
  return {
    id: Number(table.getAttribute("id") ?? "1"),
    name: table.getAttribute("name") ?? table.getAttribute("displayName") ?? "Table1",
    displayName: table.getAttribute("displayName") ?? table.getAttribute("name") ?? "Table1",
    range: parseCellRangeRef(ref, sheetId),
    headerRowCount: Number(table.getAttribute("headerRowCount") ?? "1"),
    totalsRowShown: table.getAttribute("totalsRowShown") === "1" || table.getAttribute("totalsRowShown") === "true",
    columns: elements(table, "tableColumn").map((column, index) => ({
      id: Number(column.getAttribute("id") ?? index + 1),
      name: column.getAttribute("name") ?? `Column${index + 1}`,
    })),
  };
}

function applySheetMetadata(sheetXml: string, sheet: WorksheetModel): void {
  const doc = parseXml(sheetXml);

  for (const col of elements(doc, "col")) {
    const min = Number(col.getAttribute("min") ?? "0");
    const max = Number(col.getAttribute("max") ?? "0");
    if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min) {
      continue;
    }
    const widthAttr = col.getAttribute("width");
    const hidden = col.getAttribute("hidden") === "1" || col.getAttribute("hidden") === "true";
    const width = widthAttr ? excelWidthToPx(Number(widthAttr)) : undefined;
    for (let index = min; index <= Math.min(max, 16_384); index += 1) {
      const existing = sheet.columnMetadata.get(index) ?? {};
      sheet.columnMetadata.set(index, {
        ...existing,
        width: width ?? existing.width,
        hidden: hidden || existing.hidden,
      });
      if (hidden) {
        sheet.hiddenColumns.add(index);
      }
    }
  }

  for (const row of elements(doc, "row")) {
    const index = Number(row.getAttribute("r") ?? "0");
    if (!Number.isInteger(index) || index < 1) {
      continue;
    }
    const heightAttr = row.getAttribute("ht");
    const hidden = row.getAttribute("hidden") === "1" || row.getAttribute("hidden") === "true";
    const existing = sheet.rowMetadata.get(index) ?? {};
    sheet.rowMetadata.set(index, {
      ...existing,
      height: heightAttr ? pointsToPx(Number(heightAttr)) : existing.height,
      hidden: hidden || existing.hidden,
    });
    if (hidden) {
      sheet.hiddenRows.add(index);
    }
  }

  sheet.mergedCells = elements(doc, "mergeCell")
    .map((mergeCell) => mergeCell.getAttribute("ref") ?? "")
    .filter(Boolean)
    .map((ref) => parseCellRangeRef(ref, sheet.id));

  sheet.autoFilters = elements(doc, "autoFilter")
    .map((autoFilter) => autoFilter.getAttribute("ref") ?? "")
    .filter(Boolean)
    .map((ref) => ({ range: parseCellRangeRef(ref, sheet.id) }));

  sheet.conditionalFormatting = elements(doc, "conditionalFormatting").flatMap((conditionalFormatting) =>
    parseConditionalFormatting(conditionalFormatting, sheet.id),
  );

  sheet.dataValidation = elements(doc, "dataValidation").flatMap((dataValidation) => parseDataValidation(dataValidation, sheet.id));

  const sheetProtection = elements(doc, "sheetProtection")[0];
  sheet.sheetProtection = sheetProtection ? { attributes: elementAttributes(sheetProtection) } : null;

  const printOptions = elements(doc, "printOptions")[0];
  const pageMargins = elements(doc, "pageMargins")[0];
  const pageSetup = elements(doc, "pageSetup")[0];
  sheet.pageSetup = {
    printOptions: printOptions ? elementAttributes(printOptions) : {},
    pageMargins: pageMargins ? elementAttributes(pageMargins) : {},
    pageSetup: pageSetup ? elementAttributes(pageSetup) : {},
  };

  const pane = elements(doc, "pane")[0];
  if (pane) {
    const state = pane.getAttribute("state");
    if (state === "frozen" || state === "frozenSplit") {
      sheet.panes = {
        frozenRows: Math.max(0, Math.trunc(Number(pane.getAttribute("ySplit") ?? "0"))),
        frozenCols: Math.max(0, Math.trunc(Number(pane.getAttribute("xSplit") ?? "0"))),
      };
    }
  }
}

function parseCellRef(ref: string): { row: number; col: number } {
  const match = /^([A-Z]+)([1-9][0-9]*)$/.exec(ref);
  if (!match) {
    throw new Error(`Invalid cell reference in sheet XML: ${ref}`);
  }
  return {
    col: columnNameToNumber(match[1]),
    row: Number(match[2]),
  };
}

function parseCellRangeRef(ref: string, sheetId: string): CellRange {
  const [startRef, endRef = startRef] = ref.split(":");
  return normalizeRange(parseA1Reference(startRef, sheetId), parseA1Reference(endRef, sheetId));
}

function parseSqref(value: string, sheetId: string): CellRange[] {
  return value
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .map((ref) => parseCellRangeRef(ref, sheetId));
}

function parseConditionalFormatting(element: Element, sheetId: string): ConditionalFormattingRule[] {
  const sqrefValue = element.getAttribute("sqref");
  if (!sqrefValue) {
    return [];
  }
  const ranges = parseSqref(sqrefValue, sheetId);
  if (ranges.length === 0) {
    return [];
  }
  return [
    {
      ranges,
      attributes: elementAttributes(element),
      rulesXml: [...element.children].map((child) => serializeXmlElement(child)),
    },
  ];
}

function parseDataValidation(element: Element, sheetId: string): DataValidationRule[] {
  const sqref = element.getAttribute("sqref");
  if (!sqref) {
    return [];
  }
  const ranges = parseSqref(sqref, sheetId);
  if (ranges.length === 0) {
    return [];
  }
  return [
    {
      ranges,
      attributes: elementAttributes(element),
      formula1: firstText(element, "formula1") || undefined,
      formula2: firstText(element, "formula2") || undefined,
    },
  ];
}

function elementAttributes(element: Element): Record<string, string> {
  const attributes: Record<string, string> = {};
  for (const attribute of [...element.attributes]) {
    attributes[attribute.name] = attribute.value;
  }
  return attributes;
}

function serializeXmlElement(element: Element): string {
  return new XMLSerializer().serializeToString(element);
}

function parseNumericOrText(text: string): FormulaValue {
  const number = Number(text);
  return Number.isFinite(number) ? number : text;
}

function buildRows(sheet: WorksheetModel, internSharedString: (value: string) => number): Map<number, string[]> {
  const rows = new Map<number, string[]>();
  const records = [...sheet.cells.values()].sort((a, b) => a.address.row - b.address.row || a.address.col - b.address.col);
  for (const record of records) {
    const xml = cellXml(record, internSharedString);
    if (!xml) {
      continue;
    }
    const row = rows.get(record.address.row) ?? [];
    row.push(xml);
    rows.set(record.address.row, row);
  }
  return rows;
}

async function readText(zip: JSZip, path: string): Promise<string> {
  const file = zip.file(path);
  if (!file) {
    throw new Error(`Missing required Open XML part: ${path}`);
  }
  return file.async("text");
}

async function maybeReadText(zip: JSZip, path: string): Promise<string | null> {
  return (await zip.file(path)?.async("text")) ?? null;
}

function generatedOpenXmlPaths(workbook: WorkbookModel, importedWorksheetPaths: string[] = []): Set<string> {
  const generated = new Set([
    "[Content_Types].xml",
    "_rels/.rels",
    "docProps/core.xml",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/sharedStrings.xml",
    "xl/styles.xml",
    ...workbook.worksheets.map((_sheet, index) => `xl/worksheets/sheet${index + 1}.xml`),
    ...importedWorksheetPaths,
  ]);
  workbook.worksheets.forEach((sheet, index) => {
    if (sheet.comments.length > 0) {
      generated.add(`xl/comments${index + 1}.xml`);
    }
    sheet.tables.forEach((_table, tableIndex) => {
      generated.add(`xl/tables/table${index + 1}_${tableIndex + 1}.xml`);
    });
    if (sheet.comments.length > 0 || sheet.preservedRelationships.length > 0) {
      generated.add(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`);
    }
    if (sheet.tables.length > 0) {
      generated.add(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`);
    }
  });
  return generated;
}

async function preserveUnsupportedParts(
  zip: JSZip,
  workbook: WorkbookModel,
  options: {
    contentTypesXml: string;
    workbookRelsXml: string;
    packageRelsXml: string;
    generatedWorksheetPaths: string[];
    generatedExtraPaths: string[];
  },
): Promise<void> {
  const contentTypes = parseContentTypes(options.contentTypesXml);
  const generated = generatedOpenXmlPaths(workbook, [...options.generatedWorksheetPaths, ...options.generatedExtraPaths]);
  workbook.preservedContentTypes = new Map([...contentTypes.overrides].filter(([path]) => !generated.has(path)));
  workbook.preservedDefaultContentTypes = contentTypes.defaults;
  workbook.preservedWorkbookRelationships = parseRelationships(options.workbookRelsXml).filter((rel) => !isGeneratedWorkbookRelationship(rel));
  workbook.preservedPackageRelationships = parseRelationships(options.packageRelsXml).filter((rel) => !isGeneratedPackageRelationship(rel));

  const reads: Promise<void>[] = [];
  zip.forEach((path, entry) => {
    if (!entry.dir && !generated.has(path)) {
      reads.push(
        entry.async("uint8array").then((bytes) => {
          workbook.preservedUnknownParts.set(path, bytes);
        }),
      );
    }
  });
  await Promise.all(reads);
}

function parseXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const error = doc.querySelector("parsererror");
  if (error) {
    throw new Error(error.textContent ?? "XML parse error");
  }
  return doc;
}

function elements(parent: ParentNode, localName: string): Element[] {
  const scope = parent as Document | Element;
  const byName = [...scope.getElementsByTagName(localName)];
  const byNamespace = [...scope.getElementsByTagNameNS("*", localName)];
  const unique = new Map<Element, Element>();
  for (const element of [...byName, ...byNamespace]) {
    unique.set(element, element);
  }
  return [...unique.values()];
}

function firstText(parent: Element, localName: string): string {
  return elements(parent, localName)[0]?.textContent ?? "";
}

function parseContentTypes(xml: string): { defaults: Map<string, string>; overrides: Map<string, string> } {
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  const doc = parseXml(xml);
  for (const element of elements(doc, "Default")) {
    const extension = element.getAttribute("Extension");
    const contentType = element.getAttribute("ContentType");
    if (extension && contentType) {
      defaults.set(extension, contentType);
    }
  }
  for (const element of elements(doc, "Override")) {
    const partName = element.getAttribute("PartName");
    const contentType = element.getAttribute("ContentType");
    if (partName && contentType) {
      overrides.set(partName.replace(/^\//, ""), contentType);
    }
  }
  return { defaults, overrides };
}

function parseRelationships(xml: string): OpenXmlRelationship[] {
  if (!xml.trim()) {
    return [];
  }
  const doc = parseXml(xml);
  return elements(doc, "Relationship")
    .map((element) => ({
      id: element.getAttribute("Id") ?? "",
      type: element.getAttribute("Type") ?? "",
      target: element.getAttribute("Target") ?? "",
      targetMode: element.getAttribute("TargetMode") ?? undefined,
    }))
    .filter((relationship) => relationship.id && relationship.type && relationship.target);
}

function isGeneratedWorkbookRelationship(relationship: OpenXmlRelationship): boolean {
  return (
    relationship.type.endsWith("/worksheet") ||
    relationship.type.endsWith("/styles") ||
    relationship.type.endsWith("/sharedStrings")
  );
}

function isCommentsRelationship(relationship: OpenXmlRelationship): boolean {
  return relationship.type === COMMENTS_RELATIONSHIP_TYPE || relationship.type.endsWith("/comments");
}

function isTableRelationship(relationship: OpenXmlRelationship): boolean {
  return relationship.type === TABLE_RELATIONSHIP_TYPE || relationship.type.endsWith("/table");
}

function isGeneratedWorksheetRelationship(relationship: OpenXmlRelationship): boolean {
  return isCommentsRelationship(relationship) || isTableRelationship(relationship);
}

function isGeneratedPackageRelationship(relationship: OpenXmlRelationship): boolean {
  return relationship.type.endsWith("/officeDocument") || relationship.type.endsWith("/metadata/core-properties");
}

function worksheetRelsPath(sheetPath: string): string {
  const slashIndex = sheetPath.lastIndexOf("/");
  const directory = slashIndex >= 0 ? sheetPath.slice(0, slashIndex + 1) : "";
  const fileName = slashIndex >= 0 ? sheetPath.slice(slashIndex + 1) : sheetPath;
  return `${directory}_rels/${fileName}.rels`;
}

function resolveRelationshipTarget(sourcePartPath: string, target: string): string {
  if (target.startsWith("/")) {
    return target.slice(1);
  }
  const slashIndex = sourcePartPath.lastIndexOf("/");
  const directory = slashIndex >= 0 ? sourcePartPath.slice(0, slashIndex + 1) : "";
  const parts = `${directory}${target}`.split("/");
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === ".") {
      continue;
    }
    if (part === "..") {
      resolved.pop();
      continue;
    }
    resolved.push(part);
  }
  return resolved.join("/");
}

function reIdRelationships(relationships: OpenXmlRelationship[], start: number): OpenXmlRelationship[] {
  return relationships.map((relationship, index) => ({
    ...relationship,
    id: `rId${start + index}`,
  }));
}

function relationshipXml(relationship: OpenXmlRelationship): string {
  const targetMode = relationship.targetMode ? ` TargetMode="${xmlEscape(relationship.targetMode)}"` : "";
  return `  <Relationship Id="${xmlEscape(relationship.id)}" Type="${xmlEscape(relationship.type)}" Target="${xmlEscape(relationship.target)}"${targetMode}/>`;
}

function contentTypesXml(workbook: WorkbookModel): string {
  const defaults = new Map<string, string>([
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
  ]);
  for (const [extension, contentType] of workbook.preservedDefaultContentTypes) {
    defaults.set(extension, contentType);
  }
  if (workbook.macroEnabled || workbook.preservedUnknownParts.has("xl/vbaProject.bin")) {
    defaults.set("bin", "application/vnd.ms-office.vbaProject");
  }

  const overrides = new Map<string, string>();
  overrides.set("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
  overrides.set(
    "xl/workbook.xml",
    workbook.macroEnabled
      ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
      : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
  );
  workbook.worksheets.forEach((_sheet, index) => {
    overrides.set(`xl/worksheets/sheet${index + 1}.xml`, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
  });
  workbook.worksheets.forEach((sheet, index) => {
    if (sheet.comments.length > 0) {
      overrides.set(`xl/comments${index + 1}.xml`, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");
    }
    sheet.tables.forEach((_table, tableIndex) => {
      overrides.set(`xl/tables/table${index + 1}_${tableIndex + 1}.xml`, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
    });
  });
  overrides.set("xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
  overrides.set("xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
  for (const [path, contentType] of workbook.preservedContentTypes) {
    if (!generatedOpenXmlPaths(workbook).has(path)) {
      overrides.set(path, contentType);
    }
  }

  const defaultXml = [...defaults.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([extension, contentType]) => `  <Default Extension="${xmlEscape(extension)}" ContentType="${xmlEscape(contentType)}"/>`)
    .join("\n");
  const overrideXml = [...overrides.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([path, contentType]) => `  <Override PartName="/${xmlEscape(path)}" ContentType="${xmlEscape(contentType)}"/>`)
    .join("\n");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
${defaultXml}
${overrideXml}
</Types>`;
}

function packageRelsXml(workbook: WorkbookModel): string {
  const relationships: OpenXmlRelationship[] = [
    {
      id: "rId1",
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
      target: "xl/workbook.xml",
    },
    {
      id: "rId2",
      type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
      target: "docProps/core.xml",
    },
    ...reIdRelationships(workbook.preservedPackageRelationships, 3),
  ];
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${relationships.map(relationshipXml).join("\n")}
</Relationships>`;
}

function workbookRelsXml(workbook: WorkbookModel): string {
  const relationships: OpenXmlRelationship[] = workbook.worksheets.map((_sheet, index) => ({
    id: `rId${index + 1}`,
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    target: `worksheets/sheet${index + 1}.xml`,
  }));
  relationships.push({
    id: `rId${relationships.length + 1}`,
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    target: "styles.xml",
  });
  relationships.push({
    id: `rId${relationships.length + 1}`,
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
    target: "sharedStrings.xml",
  });
  relationships.push(...reIdRelationships(workbook.preservedWorkbookRelationships, relationships.length + 1));

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${relationships.map(relationshipXml).join("\n")}
</Relationships>`;
}

function worksheetRelsXml(sheet: WorksheetModel, index: number): string {
  const relationships: OpenXmlRelationship[] = [];
  if (sheet.comments.length > 0) {
    relationships.push({
      id: `rId${relationships.length + 1}`,
      type: COMMENTS_RELATIONSHIP_TYPE,
      target: `../comments${index}.xml`,
    });
  }
  for (const [tableIndex] of sheet.tables.entries()) {
    relationships.push({
      id: `rId${relationships.length + 1}`,
      type: TABLE_RELATIONSHIP_TYPE,
      target: `../tables/table${index}_${tableIndex + 1}.xml`,
    });
  }
  relationships.push(...reIdRelationships(sheet.preservedRelationships, relationships.length + 1));
  if (relationships.length === 0) {
    return "";
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${relationships.map(relationshipXml).join("\n")}
</Relationships>`;
}

function workbookXml(workbook: WorkbookModel): string {
  const sheetsXml = workbook.worksheets
    .map((sheet, index) => `    <sheet name="${xmlEscape(sheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`)
    .join("\n");
  const definedNames = definedNamesXml(workbook);
  const calcMode = workbook.calculationSettings.mode === "manual" ? "manual" : "auto";
  const iterative = workbook.calculationSettings.iterative ? ' iterate="1"' : "";
  const iterateCount = workbook.calculationSettings.iterative ? ` iterateCount="${Math.max(1, Math.trunc(workbook.calculationSettings.maxIterations))}"` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="${workbook.metadata.dateSystem === "1904" ? 1 : 0}"/>
  ${protectionXml("workbookProtection", workbook.workbookProtection)}
  <sheets>
${sheetsXml}
  </sheets>
  ${definedNames}
  <calcPr calcMode="${calcMode}"${iterative}${iterateCount}/>
</workbook>`;
}

function protectionXml(elementName: "workbookProtection" | "sheetProtection", protection: OpenXmlProtection | null): string {
  return protection ? `<${elementName}${xmlAttributes(protection.attributes)}/>` : "";
}

function definedNamesXml(workbook: WorkbookModel): string {
  const entries: { name: string; target: CellRange | string; localSheetId?: number }[] = [
    ...[...workbook.definedNames.entries()].map(([name, target]) => ({ name, target })),
    ...[...workbook.sheetDefinedNames.entries()].flatMap(([sheetId, names]) => {
      const localSheetId = workbook.worksheets.findIndex((sheet) => sheet.id === sheetId);
      if (localSheetId < 0) {
        return [];
      }
      return [...names.entries()].map(([name, target]) => ({ name, target, localSheetId }));
    }),
  ];
  if (entries.length === 0) {
    return "";
  }
  const xml = entries
    .sort((left, right) => (left.localSheetId ?? -1) - (right.localSheetId ?? -1) || left.name.localeCompare(right.name))
    .map((entry) => {
      const scope = entry.localSheetId === undefined ? "" : ` localSheetId="${entry.localSheetId}"`;
      return `    <definedName name="${xmlEscape(entry.name)}"${scope}>${xmlEscape(definedNameTargetXml(entry.target, workbook))}</definedName>`;
    })
    .join("\n");
  return `<definedNames>\n${xml}\n  </definedNames>`;
}

function definedNameTargetXml(target: CellRange | string, workbook: WorkbookModel): string {
  if (typeof target === "string") {
    return target.startsWith("=") ? target.slice(1) : target;
  }
  const sheet = workbook.worksheets.find((candidate) => candidate.id === target.sheetId);
  const sheetName = sheet?.name ?? target.sheetId;
  const start = absoluteA1({ row: target.startRow, col: target.startCol });
  const end = absoluteA1({ row: target.endRow, col: target.endCol });
  return `${quoteSheetName(sheetName)}!${start === end ? start : `${start}:${end}`}`;
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteA1(address: { row: number; col: number }): string {
  return `$${columnNumberToName(address.col)}$${address.row}`;
}

function corePropsXml(workbook: WorkbookModel): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${xmlEscape(workbook.metadata.name)}</dc:title>
  <dcterms:created xsi:type="dcterms:W3CDTF">${workbook.metadata.createdAt}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${workbook.metadata.modifiedAt}</dcterms:modified>
</cp:coreProperties>`;
}

function stylesXml(workbook: WorkbookModel): string {
  return workbook.styles[0]?.sourceXml ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Aptos"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
}

function sheetViewsXml(sheet: WorksheetModel): string {
  const frozenCols = Math.max(0, Math.trunc(sheet.panes.frozenCols));
  const frozenRows = Math.max(0, Math.trunc(sheet.panes.frozenRows));
  if (frozenCols === 0 && frozenRows === 0) {
    return "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>";
  }
  const topLeftCell = toA1({ row: frozenRows + 1, col: frozenCols + 1 });
  const paneAttrs = [
    frozenCols > 0 ? `xSplit="${frozenCols}"` : "",
    frozenRows > 0 ? `ySplit="${frozenRows}"` : "",
    `topLeftCell="${topLeftCell}"`,
    `activePane="${paneNameForFrozenSplit(frozenRows, frozenCols)}"`,
    "state=\"frozen\"",
  ]
    .filter(Boolean)
    .join(" ");
  return `<sheetViews><sheetView workbookViewId="0"><pane ${paneAttrs}/></sheetView></sheetViews>`;
}

function paneNameForFrozenSplit(frozenRows: number, frozenCols: number): "bottomRight" | "bottomLeft" | "topRight" {
  if (frozenRows > 0 && frozenCols > 0) {
    return "bottomRight";
  }
  return frozenRows > 0 ? "bottomLeft" : "topRight";
}

function columnMetadataXml(sheet: WorksheetModel): string {
  const columns = new Set([...sheet.columnMetadata.keys(), ...sheet.hiddenColumns]);
  if (columns.size === 0) {
    return "";
  }
  const xml = [...columns]
    .sort((a, b) => a - b)
    .map((col) => {
      const metadata = sheet.columnMetadata.get(col);
      const hidden = sheet.hiddenColumns.has(col) || metadata?.hidden;
      const width = metadata?.width ? ` width="${pxToExcelWidth(metadata.width)}" customWidth="1"` : "";
      const hiddenAttr = hidden ? ' hidden="1"' : "";
      return `<col min="${col}" max="${col}"${width}${hiddenAttr}/>`;
    })
    .join("");
  return `<cols>${xml}</cols>`;
}

function rowXmlFragment(row: number, sheet: WorksheetModel, cells: string[]): string {
  const metadata = sheet.rowMetadata.get(row);
  const hidden = sheet.hiddenRows.has(row) || metadata?.hidden;
  const height = metadata?.height ? ` ht="${pxToPoints(metadata.height)}" customHeight="1"` : "";
  const hiddenAttr = hidden ? ' hidden="1"' : "";
  return `<row r="${row}"${height}${hiddenAttr}>${cells.join("")}</row>`;
}

function rangeRef(range: CellRange): string {
  return `${toA1({ row: range.startRow, col: range.startCol })}:${toA1({ row: range.endRow, col: range.endCol })}`;
}

function sqref(ranges: CellRange[]): string {
  return ranges.map(rangeRef).join(" ");
}

function pointsToPx(points: number): number {
  return Math.round(points * (96 / 72));
}

function pxToPoints(px: number): string {
  return trimNumber(px * (72 / 96));
}

function excelWidthToPx(width: number): number {
  return Math.max(8, Math.round(width * 7 + 5));
}

function pxToExcelWidth(px: number): string {
  return trimNumber(Math.max(0, (px - 5) / 7));
}

function trimNumber(value: number): string {
  return Number(value.toFixed(4)).toString();
}

function dataValidationsXml(rules: DataValidationRule[]): string {
  if (rules.length === 0) {
    return "";
  }
  const ruleXml = rules
    .map((rule) => {
      const attributes = {
        ...rule.attributes,
        sqref: sqref(rule.ranges),
      };
      const formula1 = rule.formula1 !== undefined ? `<formula1>${xmlEscape(rule.formula1)}</formula1>` : "";
      const formula2 = rule.formula2 !== undefined ? `<formula2>${xmlEscape(rule.formula2)}</formula2>` : "";
      return `<dataValidation${xmlAttributes(attributes)}>${formula1}${formula2}</dataValidation>`;
    })
    .join("");
  return `<dataValidations count="${rules.length}">${ruleXml}</dataValidations>`;
}

function tablePartsXml(sheet: WorksheetModel): string {
  if (sheet.tables.length === 0) {
    return "";
  }
  const parts = sheet.tables.map((_table, index) => `<tablePart r:id="rId${sheet.comments.length > 0 ? index + 2 : index + 1}"/>`).join("");
  return `<tableParts count="${sheet.tables.length}">${parts}</tableParts>`;
}

function tableXml(table: WorksheetTable): string {
  const columns = table.columns.length > 0 ? table.columns : inferTableColumns(table);
  const columnsXml = columns.map((column) => `<tableColumn id="${column.id}" name="${xmlEscape(column.name)}"/>`).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${table.id}" name="${xmlEscape(table.name)}" displayName="${xmlEscape(table.displayName)}" ref="${rangeRef(table.range)}" headerRowCount="${table.headerRowCount}" totalsRowShown="${table.totalsRowShown ? 1 : 0}">
  <autoFilter ref="${rangeRef(table.range)}"/>
  <tableColumns count="${columns.length}">${columnsXml}</tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>`;
}

function inferTableColumns(table: WorksheetTable): TableColumn[] {
  const count = Math.max(1, table.range.endCol - table.range.startCol + 1);
  return Array.from({ length: count }, (_value, index) => ({ id: index + 1, name: `Column${index + 1}` }));
}

function conditionalFormattingXml(rules: ConditionalFormattingRule[]): string {
  return rules
    .map((rule) => {
      const attributes = {
        ...rule.attributes,
        sqref: sqref(rule.ranges),
      };
      return `<conditionalFormatting${xmlAttributes(attributes)}>${rule.rulesXml.join("")}</conditionalFormatting>`;
    })
    .join("");
}

function worksheetPageSetupXml(sheet: WorksheetModel): string {
  const printOptions =
    Object.keys(sheet.pageSetup.printOptions).length > 0 ? `<printOptions${xmlAttributes(sheet.pageSetup.printOptions)}/>` : "";
  const pageMargins = Object.keys(sheet.pageSetup.pageMargins).length > 0 ? `<pageMargins${xmlAttributes(sheet.pageSetup.pageMargins)}/>` : "";
  const pageSetup = Object.keys(sheet.pageSetup.pageSetup).length > 0 ? `<pageSetup${xmlAttributes(sheet.pageSetup.pageSetup)}/>` : "";
  return `${printOptions}${pageMargins}${pageSetup}`;
}

function xmlAttributes(attributes: Record<string, string>): string {
  return Object.entries(attributes)
    .filter(([, value]) => value !== "")
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([name, value]) => ` ${name}="${xmlEscape(value)}"`)
    .join("");
}

function sheetXml(sheet: WorksheetModel, rows: Map<number, string[]>): string {
  const columnXml = columnMetadataXml(sheet);
  const rowNumbers = new Set([...rows.keys(), ...sheet.rowMetadata.keys()]);
  const rowXml = [...rowNumbers]
    .sort((a, b) => a - b)
    .map((row) => rowXmlFragment(row, sheet, rows.get(row) ?? []))
    .join("");
  const mergeXml =
    sheet.mergedCells.length > 0
      ? `<mergeCells count="${sheet.mergedCells.length}">${sheet.mergedCells.map((range) => `<mergeCell ref="${rangeRef(range)}"/>`).join("")}</mergeCells>`
      : "";
  const autoFilterXml = sheet.autoFilters.length > 0 ? sheet.autoFilters.map((filter) => `<autoFilter ref="${rangeRef(filter.range)}"/>`).join("") : "";
  const conditionalFormatting = conditionalFormattingXml(sheet.conditionalFormatting);
  const validationXml = dataValidationsXml(sheet.dataValidation);
  const pageSetup = worksheetPageSetupXml(sheet);
  const tableParts = tablePartsXml(sheet);

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1"/>
  ${sheetViewsXml(sheet)}
  <sheetFormatPr defaultRowHeight="15"/>
  ${protectionXml("sheetProtection", sheet.sheetProtection)}
  ${columnXml}
  <sheetData>${rowXml}</sheetData>
  ${mergeXml}
  ${autoFilterXml}
  ${conditionalFormatting}
  ${validationXml}
  ${pageSetup}
  ${tableParts}
</worksheet>`;
}

function sharedStringsXml(sharedStrings: string[]): string {
  const values = sharedStrings.map((value) => `<si><t>${xmlEscape(value)}</t></si>`).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">${values}</sst>`;
}

function commentsXml(sheet: WorksheetModel): string {
  const comments = [...sheet.comments].sort((left, right) => left.address.row - right.address.row || left.address.col - right.address.col);
  const authors = [...new Set(comments.map((comment) => comment.author || "User"))];
  const authorIds = new Map(authors.map((author, index) => [author, index]));
  const authorsXml = authors.map((author) => `<author>${xmlEscape(author)}</author>`).join("");
  const commentsXml = comments
    .map((comment) => {
      const ref = toA1(comment.address);
      const authorId = authorIds.get(comment.author || "User") ?? 0;
      return `<comment ref="${ref}" authorId="${authorId}"><text>${commentTextXml(comment)}</text></comment>`;
    })
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors>${authorsXml}</authors>
  <commentList>${commentsXml}</commentList>
</comments>`;
}

function commentTextXml(comment: CellComment): string {
  const preserveSpace = comment.text !== comment.text.trim() || /\s{2,}/.test(comment.text);
  const spaceAttr = preserveSpace ? ' xml:space="preserve"' : "";
  return `<r><t${spaceAttr}>${xmlEscape(comment.text)}</t></r>`;
}

function cellXml(record: CellRecord, internSharedString: (value: string) => number): string {
  const ref = `${columnNumberToName(record.address.col)}${record.address.row}`;
  const style = record.styleId ? ` s="${xmlEscape(record.styleId)}"` : "";
  const { raw, value } = record;
  if (raw === "" || value === null) {
    return style ? `<c r="${ref}"${style}/>` : "";
  }
  if (raw.startsWith("=")) {
    const cached = typeof value === "number" ? `<v>${value}</v>` : "";
    return `<c r="${ref}"${style}><f>${xmlEscape(raw.slice(1))}</f>${cached}</c>`;
  }
  if (typeof value === "number") {
    return `<c r="${ref}"${style}><v>${value}</v></c>`;
  }
  if (typeof value === "boolean") {
    return `<c r="${ref}"${style} t="b"><v>${value ? 1 : 0}</v></c>`;
  }
  const text = scalarToDisplay(value);
  return `<c r="${ref}"${style} t="s"><v>${internSharedString(text)}</v></c>`;
}

function xmlEscape(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}
