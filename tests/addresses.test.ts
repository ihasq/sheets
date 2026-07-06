import { describe, expect, it } from "vitest";
import { columnNameToNumber, columnNumberToName, parseA1Reference, parseR1C1Reference, toA1 } from "../src/model/addresses";

describe("A1 address helpers", () => {
  it("handles Excel's maximum column", () => {
    expect(columnNameToNumber("XFD")).toBe(16_384);
    expect(columnNumberToName(16_384)).toBe("XFD");
  });

  it("parses absolute references and renders A1 labels", () => {
    expect(parseA1Reference("$B$12", "sheet-1")).toEqual({ sheetId: "sheet-1", row: 12, col: 2 });
    expect(toA1({ row: 1048576, col: 16384 })).toBe("XFD1048576");
  });

  it("parses absolute, relative, and mixed R1C1 references", () => {
    const base = { row: 10, col: 5 };

    expect(parseR1C1Reference("R2C3", base, "sheet-1")).toEqual({ sheetId: "sheet-1", row: 2, col: 3 });
    expect(parseR1C1Reference("R[-2]C[4]", base, "sheet-1")).toEqual({ sheetId: "sheet-1", row: 8, col: 9 });
    expect(parseR1C1Reference("R12C[-1]", base, "sheet-1")).toEqual({ sheetId: "sheet-1", row: 12, col: 4 });
    expect(parseR1C1Reference("RC", base, "sheet-1")).toEqual({ sheetId: "sheet-1", row: 10, col: 5 });
  });
});
