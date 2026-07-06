import { excelError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { coerceNumber, firstError, flattenArgs } from "../utils";

export const meta: FunctionMeta = {
  name: "AVERAGE",
  category: "Statistical",
  volatility: "stable",
  acceptsArray: true,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  const error = firstError(args);
  if (error) {
    return error;
  }
  const numbers = flattenArgs(args)
    .map(coerceNumber)
    .filter((value): value is number => typeof value === "number");

  if (numbers.length === 0) {
    return excelError("#DIV/0!", "AVERAGE requires at least one numeric value");
  }
  return numbers.reduce((total, value) => total + value, 0) / numbers.length;
}
