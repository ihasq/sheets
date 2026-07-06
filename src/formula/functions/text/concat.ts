import { isFormulaError, scalarToDisplay, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { flattenArgs } from "../utils";

export const meta: FunctionMeta = {
  name: "CONCAT",
  category: "Text",
  volatility: "stable",
  acceptsArray: true,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  const pieces: string[] = [];
  for (const value of flattenArgs(args)) {
    if (isFormulaError(value)) {
      return value;
    }
    pieces.push(scalarToDisplay(value));
  }
  return pieces.join("");
}
