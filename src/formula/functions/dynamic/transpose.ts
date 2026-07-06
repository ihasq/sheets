import { excelError, isFormulaError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";

export const meta: FunctionMeta = {
  name: "TRANSPOSE",
  category: "DynamicArray",
  volatility: "stable",
  acceptsArray: true,
  returnsArray: true,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  if (args.length !== 1) {
    return excelError("#VALUE!", "TRANSPOSE expects one argument");
  }
  const value = args[0];
  if (isFormulaError(value)) {
    return value;
  }
  const array = Array.isArray(value) ? value : [[value]];
  if (array.length === 0 || array[0]?.length === 0) {
    return excelError("#CALC!", "TRANSPOSE requires a non-empty array");
  }
  const width = Math.max(...array.map((row) => row.length));
  return Array.from({ length: width }, (_row, rowIndex) => array.map((row) => row[rowIndex] ?? null));
}
