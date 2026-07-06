import { excelError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { booleanValues, isBooleanValueList } from "./utils";

export const meta: FunctionMeta = {
  name: "OR",
  category: "Logical",
  volatility: "stable",
  acceptsArray: true,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  if (args.length === 0) {
    return excelError("#VALUE!", "OR expects at least one argument");
  }
  const values = booleanValues(args, "OR");
  if (!isBooleanValueList(values)) {
    return values;
  }
  return values.some(Boolean);
}
