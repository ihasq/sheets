import type { FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";

export const meta: FunctionMeta = {
  name: "NOW",
  category: "DateTime",
  volatility: "volatile",
  acceptsArray: false,
  returnsArray: false,
  excelCompatibility: "partial",
};

export function evaluate(_args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  return Date.now() / 86_400_000 + 25_569;
}
