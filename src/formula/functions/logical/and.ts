import { excelError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { booleanValues, isBooleanValueList } from "./utils";

export const meta: FunctionMeta = {
  name: "AND",
  category: "Logical",
  volatility: "stable",
  acceptsArray: true,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  if (args.length === 0) {
    return excelError("#VALUE!", "AND expects at least one argument");
  }
  const values = booleanValues(args, "AND");
  if (!isBooleanValueList(values)) {
    return values;
  }
  return values.every(Boolean);
}
