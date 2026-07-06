import type { FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { coerceNumber, firstError, flattenArgs } from "../utils";

export const meta: FunctionMeta = {
  name: "SUM",
  category: "Math",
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
  return flattenArgs(args).reduce<number>((total, value) => total + (coerceNumber(value) ?? 0), 0);
}
