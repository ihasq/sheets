import { excelError, isFormulaError, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { booleanFromScalar, scalarArgument } from "./utils";

export const meta: FunctionMeta = {
  name: "IF",
  category: "Logical",
  volatility: "stable",
  acceptsArray: false,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  if (args.length < 1 || args.length > 3) {
    return excelError("#VALUE!", "IF expects 1 to 3 arguments");
  }
  const test = scalarArgument(args[0], "IF");
  if (isFormulaError(test)) {
    return test;
  }
  const condition = booleanFromScalar(test, "IF");
  if (isFormulaError(condition)) {
    return condition;
  }
  return condition ? args[1] ?? true : args[2] ?? false;
}
