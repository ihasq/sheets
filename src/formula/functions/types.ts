import type { CalculationContext, FormulaValue } from "../../model/types";

export type FunctionCategory =
  | "Math"
  | "Statistical"
  | "Logical"
  | "Lookup"
  | "Reference"
  | "Text"
  | "DateTime"
  | "Financial"
  | "Information"
  | "Engineering"
  | "Database"
  | "DynamicArray";

export type FunctionMeta = {
  name: string;
  category: FunctionCategory;
  volatility: "stable" | "volatile";
  acceptsArray: boolean;
  returnsArray: boolean;
  excelCompatibility: "strict" | "partial";
};

export type FunctionContext = CalculationContext & {
  locale: string;
};

export type SheetFunctionModule = {
  meta: FunctionMeta;
  evaluate(args: FormulaValue[], ctx: FunctionContext): FormulaValue;
};
