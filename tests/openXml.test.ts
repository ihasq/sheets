import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { workbookFromXlsx, workbookToXlsx } from "../src/file/openXml";
import { createWorkbook, createWorksheet, getWorksheet, upsertCellRecord } from "../src/model/workbook";

describe("Open XML workbook IO", () => {
  it("writes and reads a minimal xlsx workbook", async () => {
    const workbook = createWorkbook("RoundTrip");
    const sheetId = workbook.activeSheetId;
    upsertCellRecord(workbook, { sheetId, row: 1, col: 1 }, "Hello", "Hello", 1);
    upsertCellRecord(workbook, { sheetId, row: 1, col: 2 }, "42", 42, 1);
    upsertCellRecord(workbook, { sheetId, row: 1, col: 3 }, "=SUM(B1:B1)", 42, 1);

    const blob = await workbookToXlsx(workbook);
    const parsed = await workbookFromXlsx(await blobToArrayBuffer(blob), "roundtrip.xlsx");
    const sheet = getWorksheet(parsed);

    expect(sheet.cells.get("1:1")?.raw).toBe("Hello");
    expect(sheet.cells.get("1:2")?.value).toBe(42);
    expect(sheet.cells.get("1:3")?.raw).toBe("=SUM(B1:B1)");
  });

  it("round-trips stylesheet XML and per-cell style indexes", async () => {
    const workbook = createWorkbook("StylesRoundTrip");
    const sheetId = workbook.activeSheetId;
    workbook.styles = [{ sourceXml: customStylesXml }];
    upsertCellRecord(workbook, { sheetId, row: 1, col: 1 }, "Styled", "Styled", 1, { styleId: "2" });
    upsertCellRecord(workbook, { sheetId, row: 2, col: 2 }, "", null, 1, { styleId: "3" });

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const styles = await zip.file("xl/styles.xml")?.async("text");
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");

    expect(styles).toContain("accentedStyle");
    expect(sheetXml).toContain('<c r="A1" s="2" t="s">');
    expect(sheetXml).toContain('<c r="B2" s="3"/>');

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "styles.xlsx");
    const parsedSheet = getWorksheet(parsed);
    expect(parsed.styles[0]?.sourceXml).toContain("accentedStyle");
    expect(parsedSheet.cells.get("1:1")?.styleId).toBe("2");
    expect(parsedSheet.cells.get("2:2")?.styleId).toBe("3");

    const roundTrippedZip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(parsed)));
    expect(await roundTrippedZip.file("xl/styles.xml")?.async("text")).toContain("accentedStyle");
    expect(await roundTrippedZip.file("xl/worksheets/sheet1.xml")?.async("text")).toContain('<c r="A1" s="2" t="s">');
  });

  it("exports every worksheet as a separate SpreadsheetML part", async () => {
    const workbook = createWorkbook("ManySheets");
    const second = createWorksheet("sheet-2", "Second");
    workbook.worksheets.push(second);
    upsertCellRecord(workbook, { sheetId: "sheet-1", row: 1, col: 1 }, "First", "First", 1);
    upsertCellRecord(workbook, { sheetId: "sheet-2", row: 2, col: 2 }, "Second", "Second", 1);

    const parsed = await workbookFromXlsx(await blobToArrayBuffer(await workbookToXlsx(workbook)), "many.xlsx");

    expect(parsed.worksheets.map((sheet) => sheet.name)).toEqual(["Sheet1", "Second"]);
    expect(parsed.worksheets[0].cells.get("1:1")?.raw).toBe("First");
    expect(parsed.worksheets[1].cells.get("2:2")?.raw).toBe("Second");
  });

  it("round-trips worksheet table metadata through table parts", async () => {
    const workbook = createWorkbook("TablesRoundTrip");
    const sheet = getWorksheet(workbook);
    sheet.tables.push({
      id: 7,
      name: "SalesTable",
      displayName: "SalesTable",
      range: { sheetId: sheet.id, startRow: 1, startCol: 1, endRow: 4, endCol: 3 },
      headerRowCount: 1,
      totalsRowShown: false,
      columns: [
        { id: 1, name: "Region" },
        { id: 2, name: "Amount" },
        { id: 3, name: "Status" },
      ],
    });

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");
    const sheetRels = await zip.file("xl/worksheets/_rels/sheet1.xml.rels")?.async("text");
    const tableXml = await zip.file("xl/tables/table1_1.xml")?.async("text");
    const contentTypes = await zip.file("[Content_Types].xml")?.async("text");

    expect(sheetXml).toContain('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>');
    expect(sheetRels).toContain('Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1_1.xml"');
    expect(tableXml).toContain('name="SalesTable" displayName="SalesTable" ref="A1:C4"');
    expect(tableXml).toContain('<tableColumn id="2" name="Amount"/>');
    expect(contentTypes).toContain("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "tables.xlsx");
    expect(getWorksheet(parsed).tables).toEqual([
      {
        id: 7,
        name: "SalesTable",
        displayName: "SalesTable",
        range: { sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 4, endCol: 3 },
        headerRowCount: 1,
        totalsRowShown: false,
        columns: [
          { id: 1, name: "Region" },
          { id: 2, name: "Amount" },
          { id: 3, name: "Status" },
        ],
      },
    ]);
  });

  it("round-trips workbook defined names", async () => {
    const workbook = createWorkbook("DefinedNamesRoundTrip");
    workbook.worksheets.push(createWorksheet("sheet-2", "Budget 2026"));
    workbook.definedNames.set("InputRange", { sheetId: "sheet-2", startRow: 2, startCol: 2, endRow: 4, endCol: 3 });
    workbook.definedNames.set("TaxRate", "=0.08");
    workbook.sheetDefinedNames.set("sheet-2", new Map([["InputRange", { sheetId: "sheet-2", startRow: 6, startCol: 2, endRow: 6, endCol: 2 }]]));

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const workbookXml = await zip.file("xl/workbook.xml")?.async("text");

    expect(workbookXml).toContain('<definedName name="InputRange">&apos;Budget 2026&apos;!$B$2:$C$4</definedName>');
    expect(workbookXml).toContain('<definedName name="InputRange" localSheetId="1">&apos;Budget 2026&apos;!$B$6</definedName>');
    expect(workbookXml).toContain('<definedName name="TaxRate">0.08</definedName>');

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "defined-names.xlsx");
    expect(parsed.definedNames.get("InputRange")).toEqual({ sheetId: "sheet-2", startRow: 2, startCol: 2, endRow: 4, endCol: 3 });
    expect(parsed.definedNames.get("TaxRate")).toBe("=0.08");
    expect(parsed.sheetDefinedNames.get("sheet-2")?.get("InputRange")).toEqual({ sheetId: "sheet-2", startRow: 6, startCol: 2, endRow: 6, endCol: 2 });
  });

  it("round-trips workbook date system and calculation settings", async () => {
    const workbook = createWorkbook("CalculationSettingsRoundTrip");
    workbook.metadata.dateSystem = "1904";
    workbook.calculationSettings = {
      mode: "manual",
      iterative: true,
      maxIterations: 25,
    };

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const workbookXml = await zip.file("xl/workbook.xml")?.async("text");

    expect(workbookXml).toContain('<workbookPr date1904="1"/>');
    expect(workbookXml).toContain('<calcPr calcMode="manual" iterate="1" iterateCount="25"/>');

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "calc-settings.xlsx");
    expect(parsed.metadata.dateSystem).toBe("1904");
    expect(parsed.calculationSettings).toEqual({ mode: "manual", iterative: true, maxIterations: 25 });
  });

  it("round-trips workbook and sheet protection metadata", async () => {
    const workbook = createWorkbook("ProtectionRoundTrip");
    const sheet = getWorksheet(workbook);
    workbook.workbookProtection = { attributes: { lockStructure: "1", workbookPassword: "ABCD" } };
    sheet.sheetProtection = { attributes: { sheet: "1", objects: "1", password: "1234" } };

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const workbookXml = await zip.file("xl/workbook.xml")?.async("text");
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");

    expect(workbookXml).toContain('<workbookProtection lockStructure="1" workbookPassword="ABCD"/>');
    expect(sheetXml).toContain('<sheetProtection objects="1" password="1234" sheet="1"/>');

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "protection.xlsx");
    expect(parsed.workbookProtection).toEqual({ attributes: { lockStructure: "1", workbookPassword: "ABCD" } });
    expect(getWorksheet(parsed).sheetProtection).toEqual({ attributes: { objects: "1", password: "1234", sheet: "1" } });
  });

  it("round-trips row, column, merged-cell, auto-filter, conditional-formatting, data-validation, and freeze-pane metadata", async () => {
    const workbook = createWorkbook("LayoutRoundTrip");
    const sheet = getWorksheet(workbook);
    sheet.rowMetadata.set(2, { height: 36 });
    sheet.rowMetadata.set(3, { hidden: true });
    sheet.hiddenRows.add(3);
    sheet.columnMetadata.set(2, { width: 145 });
    sheet.columnMetadata.set(3, { hidden: true });
    sheet.hiddenColumns.add(3);
    sheet.mergedCells.push({ sheetId: sheet.id, startRow: 1, startCol: 1, endRow: 2, endCol: 2 });
    sheet.autoFilters.push({ range: { sheetId: sheet.id, startRow: 1, startCol: 1, endRow: 5, endCol: 4 } });
    sheet.conditionalFormatting.push(
      {
        ranges: [{ sheetId: sheet.id, startRow: 2, startCol: 1, endRow: 6, endCol: 1 }],
        attributes: { sqref: "A2:A6" },
        rulesXml: ['<cfRule type="cellIs" priority="1" operator="greaterThan"><formula>100</formula></cfRule>'],
      },
      {
        ranges: [{ sheetId: sheet.id, startRow: 2, startCol: 2, endRow: 6, endCol: 2 }],
        attributes: { sqref: "B2:B6", pivot: "0" },
        rulesXml: [
          '<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00B050"/></colorScale></cfRule>',
        ],
      },
    );
    sheet.dataValidation.push(
      {
        ranges: [{ sheetId: sheet.id, startRow: 2, startCol: 4, endRow: 6, endCol: 4 }],
        attributes: { type: "list", allowBlank: "1", showErrorMessage: "1" },
        formula1: '"Open,Closed"',
      },
      {
        ranges: [
          { sheetId: sheet.id, startRow: 2, startCol: 5, endRow: 6, endCol: 5 },
          { sheetId: sheet.id, startRow: 2, startCol: 6, endRow: 6, endCol: 6 },
        ],
        attributes: { type: "decimal", operator: "between" },
        formula1: "0",
        formula2: "1",
      },
    );
    sheet.pageSetup = {
      printOptions: { gridLines: "1" },
      pageMargins: { left: "0.25", right: "0.25", top: "0.75", bottom: "0.75", header: "0.3", footer: "0.3" },
      pageSetup: { orientation: "landscape", paperSize: "9" },
    };
    sheet.panes = { frozenRows: 2, frozenCols: 1 };
    upsertCellRecord(workbook, { sheetId: sheet.id, row: 1, col: 1 }, "Merged", "Merged", 1);

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");
    expect(sheetXml).toContain("<dataValidations count=\"2\">");
    expect(sheetXml).toContain('<conditionalFormatting sqref="A2:A6"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting>');
    expect(sheetXml).toContain('<conditionalFormatting pivot="0" sqref="B2:B6">');
    expect(sheetXml).toContain("<formula1>&quot;Open,Closed&quot;</formula1>");
    expect(sheetXml).toContain("<formula2>1</formula2>");
    expect(sheetXml).toContain('<printOptions gridLines="1"/>');
    expect(sheetXml).toContain('<pageMargins bottom="0.75" footer="0.3" header="0.3" left="0.25" right="0.25" top="0.75"/>');
    expect(sheetXml).toContain('<pageSetup orientation="landscape" paperSize="9"/>');

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "layout.xlsx");
    const parsedSheet = getWorksheet(parsed);

    expect(parsedSheet.rowMetadata.get(2)?.height).toBe(36);
    expect(parsedSheet.hiddenRows.has(3)).toBe(true);
    expect(parsedSheet.columnMetadata.get(2)?.width).toBe(145);
    expect(parsedSheet.hiddenColumns.has(3)).toBe(true);
    expect(parsedSheet.mergedCells).toEqual([{ sheetId: parsedSheet.id, startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]);
    expect(parsedSheet.autoFilters).toEqual([{ range: { sheetId: parsedSheet.id, startRow: 1, startCol: 1, endRow: 5, endCol: 4 } }]);
    expect(parsedSheet.conditionalFormatting).toEqual([
      {
        ranges: [{ sheetId: parsedSheet.id, startRow: 2, startCol: 1, endRow: 6, endCol: 1 }],
        attributes: { sqref: "A2:A6" },
        rulesXml: ['<cfRule xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" type="cellIs" priority="1" operator="greaterThan"><formula>100</formula></cfRule>'],
      },
      {
        ranges: [{ sheetId: parsedSheet.id, startRow: 2, startCol: 2, endRow: 6, endCol: 2 }],
        attributes: { pivot: "0", sqref: "B2:B6" },
        rulesXml: [
          '<cfRule xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00B050"/></colorScale></cfRule>',
        ],
      },
    ]);
    expect(parsedSheet.dataValidation).toEqual([
      {
        ranges: [{ sheetId: parsedSheet.id, startRow: 2, startCol: 4, endRow: 6, endCol: 4 }],
        attributes: { allowBlank: "1", showErrorMessage: "1", sqref: "D2:D6", type: "list" },
        formula1: '"Open,Closed"',
      },
      {
        ranges: [
          { sheetId: parsedSheet.id, startRow: 2, startCol: 5, endRow: 6, endCol: 5 },
          { sheetId: parsedSheet.id, startRow: 2, startCol: 6, endRow: 6, endCol: 6 },
        ],
        attributes: { operator: "between", sqref: "E2:E6 F2:F6", type: "decimal" },
        formula1: "0",
        formula2: "1",
      },
    ]);
    expect(parsedSheet.pageSetup).toEqual({
      printOptions: { gridLines: "1" },
      pageMargins: { bottom: "0.75", footer: "0.3", header: "0.3", left: "0.25", right: "0.25", top: "0.75" },
      pageSetup: { orientation: "landscape", paperSize: "9" },
    });
    expect(parsedSheet.panes).toEqual({ frozenRows: 2, frozenCols: 1 });
  });

  it("writes Excel-compatible active panes for one-axis freeze shortcuts", async () => {
    const workbook = createWorkbook("FreezeShortcuts");
    const sheet = getWorksheet(workbook);

    sheet.panes = { frozenRows: 1, frozenCols: 0 };
    let zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    let sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");
    expect(sheetXml).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');

    sheet.panes = { frozenRows: 0, frozenCols: 1 };
    zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    sheetXml = await zip.file("xl/worksheets/sheet1.xml")?.async("text");
    expect(sheetXml).toContain('<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/>');
  });

  it("round-trips worksheet note comments through SpreadsheetML comment parts", async () => {
    const workbook = createWorkbook("CommentsRoundTrip");
    const sheet = getWorksheet(workbook);
    sheet.comments.push({
      id: "comment-1",
      address: { sheetId: sheet.id, row: 3, col: 2 },
      author: "Analyst",
      text: "Check this assumption",
      createdAt: "2026-07-06T00:00:00.000Z",
      updatedAt: "2026-07-06T00:00:00.000Z",
      kind: "note",
    });

    const zip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const commentPart = await zip.file("xl/comments1.xml")?.async("text");
    const worksheetRels = await zip.file("xl/worksheets/_rels/sheet1.xml.rels")?.async("text");
    const contentTypes = await zip.file("[Content_Types].xml")?.async("text");

    expect(commentPart).toContain('<author>Analyst</author>');
    expect(commentPart).toContain('<comment ref="B3" authorId="0">');
    expect(commentPart).toContain("Check this assumption");
    expect(worksheetRels).toContain("relationships/comments");
    expect(worksheetRels).toContain("../comments1.xml");
    expect(contentTypes).toContain("application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml");

    const parsed = await workbookFromXlsx(await zip.generateAsync({ type: "arraybuffer" }), "comments.xlsx");
    const parsedComment = getWorksheet(parsed).comments[0];
    expect(parsedComment).toMatchObject({
      address: { sheetId: "sheet-1", row: 3, col: 2 },
      author: "Analyst",
      text: "Check this assumption",
      kind: "note",
    });
  });

  it("preserves unsupported Open XML parts and macro relationships", async () => {
    const workbook = createWorkbook("MacroRoundTrip");
    upsertCellRecord(workbook, { sheetId: workbook.activeSheetId, row: 1, col: 1 }, "Data", "Data", 1);
    const baseZip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(workbook)));
    const workbookRels = await baseZip.file("xl/_rels/workbook.xml.rels")?.async("text");
    const contentTypes = await baseZip.file("[Content_Types].xml")?.async("text");
    if (!workbookRels || !contentTypes) {
      throw new Error("Base workbook ZIP was incomplete");
    }

    baseZip.file("xl/vbaProject.bin", new Uint8Array([1, 2, 3, 4]));
    baseZip.file("customXml/item1.xml", "<customData>kept</customData>");
    baseZip.file(
      "xl/_rels/workbook.xml.rels",
      workbookRels.replace(
        "</Relationships>",
        '  <Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>\n</Relationships>',
      ),
    );
    baseZip.file(
      "[Content_Types].xml",
      contentTypes.replace(
        "</Types>",
        '  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>\n  <Override PartName="/customXml/item1.xml" ContentType="application/xml"/>\n</Types>',
      ),
    );

    const loaded = await workbookFromXlsx(await baseZip.generateAsync({ type: "arraybuffer" }), "macro.xlsm");
    expect(loaded.macroEnabled).toBe(true);
    expect([...loaded.preservedUnknownParts.keys()]).toEqual(expect.arrayContaining(["xl/vbaProject.bin", "customXml/item1.xml"]));

    const roundTrippedZip = await JSZip.loadAsync(await blobToArrayBuffer(await workbookToXlsx(loaded)));
    expect([...(await roundTrippedZip.file("xl/vbaProject.bin")!.async("uint8array"))]).toEqual([1, 2, 3, 4]);
    expect(await roundTrippedZip.file("customXml/item1.xml")?.async("text")).toBe("<customData>kept</customData>");
    expect(await roundTrippedZip.file("xl/_rels/workbook.xml.rels")?.async("text")).toContain("vbaProject.bin");
    expect(await roundTrippedZip.file("[Content_Types].xml")?.async("text")).toContain("application/vnd.ms-office.vbaProject");
  });
});

function blobToArrayBuffer(blob: Blob): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(blob);
  });
}

const customStylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Aptos"/></font>
    <font><b/><color rgb="FF156082"/><sz val="11"/><name val="Aptos"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="1" borderId="0" xfId="0" applyFill="1"/>
  </cellXfs>
  <cellStyles count="2">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
    <cellStyle name="accentedStyle" xfId="0"/>
  </cellStyles>
</styleSheet>`;
