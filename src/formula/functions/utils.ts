import { excelError, isFormulaError, type FormulaScalar, type FormulaValue } from "../../model/types";

export function flattenArgs(args: FormulaValue[]): FormulaScalar[] {
  const values: FormulaScalar[] = [];
  for (const arg of args) {
    if (Array.isArray(arg)) {
      for (const row of arg) {
        for (const value of row) {
          values.push(value);
        }
      }
    } else {
      values.push(arg);
    }
  }
  return values;
}

export function firstError(args: FormulaValue[]) {
  for (const value of flattenArgs(args)) {
    if (isFormulaError(value)) {
      return value;
    }
  }
  return null;
}

export function coerceNumber(value: FormulaScalar): number | null {
  if (value === null || typeof value === "boolean") {
    return null;
  }
  if (typeof value === "number") {
    return value;
  }
  if (typeof value === "string") {
    if (value.trim() === "") {
      return null;
    }
    const parsed = Number(value);
    return Number.isFinite(parsed) ? parsed : null;
  }
  return null;
}

export function requireNumber(value: FormulaScalar): number | ReturnType<typeof excelError> {
  const number = coerceNumber(value);
  return number ?? excelError("#VALUE!", "Expected a number");
}
