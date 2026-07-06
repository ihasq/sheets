import { describe, expect, it } from "vitest";
import { parseFormula } from "../src/formula/parser";
import { createWorkbook, createWorksheet } from "../src/model/workbook";

describe("formula parser", () => {
  it("parses rectangular array constants", () => {
    expect(parseFormula('={1,2;"A","B"}', "sheet-1").ast).toEqual({
      type: "array",
      rows: [
        [
          { type: "number", value: 1 },
          { type: "number", value: 2 },
        ],
        [
          { type: "string", value: "A" },
          { type: "string", value: "B" },
        ],
      ],
    });
  });

  it("collects dependencies from expressions inside array constants", () => {
    expect(parseFormula("={A1,B2;3,4}", "sheet-1").dependencies).toEqual(expect.arrayContaining([
      { sheetId: "sheet-1", row: 1, col: 1 },
      { sheetId: "sheet-1", row: 2, col: 2 },
    ]));
  });

  it("resolves absolute and quoted sheet-qualified references", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Budget 2026"));

    expect(parseFormula("='Budget 2026'!$B$3+Sheet1!A1", "sheet-1", workbook).dependencies).toEqual(expect.arrayContaining([
      { sheetId: "sheet-2", row: 3, col: 2 },
      { sheetId: "sheet-1", row: 1, col: 1 },
    ]));
  });

  it("resolves R1C1 references against the formula cell", () => {
    const base = { sheetId: "sheet-1", row: 5, col: 5 };
    const parsed = parseFormula("=R[-1]C+R1C1:R2C2", "sheet-1", undefined, base);

    expect(parsed.ast).toEqual({
      type: "binary",
      operator: "+",
      left: { type: "cell", ref: "R[-1]C", referenceStyle: "r1c1" },
      right: {
        type: "range",
        startRef: "R1C1",
        endRef: "R2C2",
        startReferenceStyle: "r1c1",
        endReferenceStyle: "r1c1",
      },
    });
    expect(parsed.dependencies).toEqual(expect.arrayContaining([
      { sheetId: "sheet-1", row: 4, col: 5 },
      { sheetId: "sheet-1", row: 1, col: 1 },
      { sheetId: "sheet-1", row: 1, col: 2 },
      { sheetId: "sheet-1", row: 2, col: 1 },
      { sheetId: "sheet-1", row: 2, col: 2 },
    ]));
  });

  it("resolves sheet-qualified R1C1 references", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Budget 2026"));

    expect(parseFormula("='Budget 2026'!R3C2", "sheet-1", workbook, { sheetId: "sheet-1", row: 9, col: 9 }).dependencies).toEqual([
      { sheetId: "sheet-2", row: 3, col: 2 },
    ]);
  });

  it("parses comparison operators below concatenation precedence", () => {
    expect(parseFormula('=A1&"x"="1200x"', "sheet-1").ast).toEqual({
      type: "binary",
      operator: "=",
      left: {
        type: "binary",
        operator: "&",
        left: { type: "cell", ref: "A1", referenceStyle: "a1" },
        right: { type: "string", value: "x" },
      },
      right: { type: "string", value: "1200x" },
    });
  });

  it("parses comparison expressions inside IF calls", () => {
    expect(parseFormula('=IF(A1>=10,"ok","low")', "sheet-1").ast).toEqual({
      type: "call",
      name: "IF",
      args: [
        {
          type: "binary",
          operator: ">=",
          left: { type: "cell", ref: "A1", referenceStyle: "a1" },
          right: { type: "number", value: 10 },
        },
        { type: "string", value: "ok" },
        { type: "string", value: "low" },
      ],
    });
  });

  it("collects dependencies from workbook defined names", () => {
    const workbook = createWorkbook();
    workbook.definedNames.set("RevenueRange", { sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 2, endCol: 1 });

    expect(parseFormula("=SUM(RevenueRange)", "sheet-1", workbook).dependencies).toEqual([
      { sheetId: "sheet-1", row: 1, col: 1 },
      { sheetId: "sheet-1", row: 2, col: 1 },
    ]);
  });

  it("prefers sheet-scoped defined names over workbook names", () => {
    const workbook = createWorkbook();
    workbook.worksheets.push(createWorksheet("sheet-2", "Local"));
    workbook.definedNames.set("Input", { sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 1, endCol: 1 });
    workbook.sheetDefinedNames.set("sheet-2", new Map([["Input", { sheetId: "sheet-2", startRow: 2, startCol: 2, endRow: 2, endCol: 2 }]]));

    expect(parseFormula("=Input", "sheet-1", workbook).dependencies).toEqual([{ sheetId: "sheet-1", row: 1, col: 1 }]);
    expect(parseFormula("=Input", "sheet-2", workbook).dependencies).toEqual([{ sheetId: "sheet-2", row: 2, col: 2 }]);
  });
});
