import { describe, expect, it } from "vitest";
import {
  createListDataValidationRule,
  listValidationForCell,
  parseListFormula,
  removeValidationForCell,
  validateCellInput,
} from "../src/model/dataValidation";
import type { CellAddress } from "../src/model/types";

const address: CellAddress = { sheetId: "sheet-1", row: 2, col: 2 };

describe("data validation helpers", () => {
  it("parses quoted SpreadsheetML list formulas", () => {
    expect(parseListFormula('"Open,Closed,Blocked"')).toEqual(["Open", "Closed", "Blocked"]);
    expect(parseListFormula('"Needs ""Quote"",Done"')).toEqual(['Needs "Quote"', "Done"]);
  });

  it("validates active list values", () => {
    const rule = createListDataValidationRule(address, ["Open", "Closed"]);

    expect(listValidationForCell([rule], address)?.values).toEqual(["Open", "Closed"]);
    expect(validateCellInput([rule], address, "Open").valid).toBe(true);
    expect(validateCellInput([rule], address, "").valid).toBe(true);
    expect(validateCellInput([rule], address, "Blocked")).toEqual({
      valid: false,
      rule,
      message: "Invalid value for B2. Choose: Open, Closed",
    });
  });

  it("removes a single validated cell without dropping the rest of a range", () => {
    const rule = {
      ...createListDataValidationRule({ sheetId: "sheet-1", row: 1, col: 1 }, ["Yes", "No"]),
      ranges: [{ sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 3, endCol: 3 }],
    };

    const remaining = removeValidationForCell([rule], { sheetId: "sheet-1", row: 2, col: 2 });

    expect(remaining).toHaveLength(1);
    expect(remaining[0].ranges).toEqual([
      { sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 1, endCol: 3 },
      { sheetId: "sheet-1", startRow: 3, startCol: 1, endRow: 3, endCol: 3 },
      { sheetId: "sheet-1", startRow: 2, startCol: 1, endRow: 2, endCol: 1 },
      { sheetId: "sheet-1", startRow: 2, startCol: 3, endRow: 2, endCol: 3 },
    ]);
  });
});
