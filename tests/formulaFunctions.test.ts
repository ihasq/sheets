import { describe, expect, it } from "vitest";
import { createWorkbook } from "../src/model/workbook";
import { evaluate as sequence } from "../src/formula/functions/dynamic/sequence";
import { evaluate as andFunction } from "../src/formula/functions/logical/and";
import { evaluate as ifFunction } from "../src/formula/functions/logical/if";
import { evaluate as notFunction } from "../src/formula/functions/logical/not";
import { evaluate as orFunction } from "../src/formula/functions/logical/or";
import { evaluate as transpose } from "../src/formula/functions/dynamic/transpose";
import type { FunctionContext } from "../src/formula/functions/types";

const ctx: FunctionContext = {
  workbook: createWorkbook(),
  locale: "en-US",
  getCellValue: () => null,
  getRangeValues: () => [],
};

describe("dynamic array functions", () => {
  it("evaluates SEQUENCE as a two-dimensional array", () => {
    expect(sequence([2, 3, 10, 5], ctx)).toEqual([
      [10, 15, 20],
      [25, 30, 35],
    ]);
  });

  it("evaluates TRANSPOSE over array arguments", () => {
    expect(
      transpose(
        [
          [
            [1, 2, 3],
            [4, 5, 6],
          ],
        ],
        ctx,
      ),
    ).toEqual([
      [1, 4],
      [2, 5],
      [3, 6],
    ]);
  });
});

describe("logical functions", () => {
  it("evaluates IF with boolean, numeric, and omitted branches", () => {
    expect(ifFunction([true, "yes", "no"], ctx)).toBe("yes");
    expect(ifFunction([0, "yes", "no"], ctx)).toBe("no");
    expect(ifFunction([false], ctx)).toBe(false);
  });

  it("evaluates AND, OR, and NOT over scalar and array arguments", () => {
    expect(andFunction([true, 1, [[true, null]]], ctx)).toBe(true);
    expect(andFunction([true, 0], ctx)).toBe(false);
    expect(orFunction([false, 0, "TRUE"], ctx)).toBe(true);
    expect(orFunction([false, [[null, false]]], ctx)).toBe(false);
    expect(notFunction([0], ctx)).toBe(true);
  });
});
