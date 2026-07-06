import { describe, expect, it } from "vitest";
import {
  conditionalFormattingSummaryForCell,
  createGreaterThanConditionalFormattingRule,
  matchingConditionalFormatForCell,
  nextConditionalFormattingPriority,
  removeConditionalFormattingForCell,
} from "../src/model/conditionalFormatting";
import type { CellAddress, ConditionalFormattingRule } from "../src/model/types";

const address: CellAddress = { sheetId: "sheet-1", row: 1, col: 1 };

describe("conditional formatting helpers", () => {
  it("creates and evaluates greater-than cell rules", () => {
    const rule = createGreaterThanConditionalFormattingRule(address, 1000, "0", 3);

    expect(rule.rulesXml[0]).toContain('type="cellIs"');
    expect(rule.rulesXml[0]).toContain('operator="greaterThan"');
    expect(conditionalFormattingSummaryForCell([rule], address)).toMatchObject({
      type: "cellIs",
      operator: "greaterThan",
      formula: "1000",
      dxfId: "0",
    });
    expect(matchingConditionalFormatForCell([rule], address, 1200)?.dxfId).toBe("0");
    expect(matchingConditionalFormatForCell([rule], address, 999)).toBeUndefined();
    expect(matchingConditionalFormatForCell([rule], address, "1200")?.dxfId).toBe("0");
  });

  it("removes one formatted cell from a range without dropping neighboring cells", () => {
    const rule: ConditionalFormattingRule = {
      ...createGreaterThanConditionalFormattingRule(address, 10, "0", 1),
      ranges: [{ sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 3, endCol: 3 }],
    };

    const remaining = removeConditionalFormattingForCell([rule], { sheetId: "sheet-1", row: 2, col: 2 });

    expect(remaining).toHaveLength(1);
    expect(remaining[0].ranges).toEqual([
      { sheetId: "sheet-1", startRow: 1, startCol: 1, endRow: 1, endCol: 3 },
      { sheetId: "sheet-1", startRow: 3, startCol: 1, endRow: 3, endCol: 3 },
      { sheetId: "sheet-1", startRow: 2, startCol: 1, endRow: 2, endCol: 1 },
      { sheetId: "sheet-1", startRow: 2, startCol: 3, endRow: 2, endCol: 3 },
    ]);
  });

  it("allocates priorities after existing rules", () => {
    const first = createGreaterThanConditionalFormattingRule(address, 10, "0", 1);
    const second = createGreaterThanConditionalFormattingRule({ ...address, row: 2 }, 20, "1", 5);

    expect(nextConditionalFormattingPriority([first, second])).toBe(6);
  });
});
