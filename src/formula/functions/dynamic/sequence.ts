import { excelError, isFormulaError, type FormulaScalar, type FormulaValue } from "../../../model/types";
import type { FunctionContext, FunctionMeta } from "../types";
import { coerceNumber } from "../utils";

export const meta: FunctionMeta = {
  name: "SEQUENCE",
  category: "DynamicArray",
  volatility: "stable",
  acceptsArray: false,
  returnsArray: true,
  excelCompatibility: "partial",
};

export function evaluate(args: FormulaValue[], _ctx: FunctionContext): FormulaValue {
  const [rowsArg, colsArg = 1, startArg = 1, stepArg = 1] = args;
  if (args.some((arg) => isFormulaError(arg))) {
    return args.find((arg) => isFormulaError(arg)) as FormulaValue;
  }
  if (args.some(Array.isArray)) {
    return excelError("#VALUE!", "SEQUENCE arguments must be scalar values");
  }

  const rows = toPositiveInt(rowsArg);
  const cols = toPositiveInt(colsArg);
  const start = coerceNumber(startArg as FormulaScalar);
  const step = coerceNumber(stepArg as FormulaScalar);
  if (!rows || !cols || start === null || step === null) {
    return excelError("#VALUE!", "SEQUENCE requires numeric arguments");
  }
  if (rows > 10_000 || cols > 1_000 || rows * cols > 100_000) {
    return excelError("#NUM!", "SEQUENCE result is too large for this calculation slice");
  }

  return Array.from({ length: rows }, (_row, rowIndex) =>
    Array.from({ length: cols }, (_col, colIndex) => start + (rowIndex * cols + colIndex) * step),
  );
}

function toPositiveInt(value: FormulaValue): number | null {
  if (Array.isArray(value)) {
    return null;
  }
  const number = coerceNumber(value);
  if (number === null || !Number.isFinite(number)) {
    return null;
  }
  const integer = Math.trunc(number);
  return integer >= 1 ? integer : null;
}
