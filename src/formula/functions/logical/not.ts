import { excelError, isFormulaError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { booleanFromScalar, scalarArgument } from "./utils";

export const meta: FunctionMeta = {
  name: "NOT",
  category: "Logical",
  volatility: "stable",
  acceptsArray: false,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  if (args.length !== 1) {
    return excelError("#VALUE!", "NOT expects exactly one argument");
  }
  const value = scalarArgument(args[0], "NOT");
  if (isFormulaError(value)) {
    return value;
  }
  const boolean = booleanFromScalar(value, "NOT");
  return isFormulaError(boolean) ? boolean : !boolean;
}
