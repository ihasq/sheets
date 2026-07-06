import { excelError, isFormulaError, type FormulaScalar, type FormulaValue } from "../../../model/types";
import { flattenArgs } from "../utils";

export function scalarArgument(value: FormulaValue, functionName: string): FormulaScalar {
  return Array.isArray(value) ? excelError("#VALUE!", `${functionName} does not support array results in this slice`) : value;
}

export function booleanFromScalar(value: FormulaScalar, functionName: string): boolean | ReturnType<typeof excelError> {
  if (value === null) {
    return false;
  }
  if (typeof value === "boolean") {
    return value;
  }
  if (typeof value === "number") {
    return value !== 0;
  }
  if (typeof value === "string") {
    if (/^true$/i.test(value.trim())) {
      return true;
    }
    if (/^false$/i.test(value.trim())) {
      return false;
    }
  }
  return excelError("#VALUE!", `${functionName} argument must be coercible to TRUE or FALSE`);
}

export function booleanValues(args: FormulaValue[], functionName: string): boolean[] | ReturnType<typeof excelError> {
  const values: boolean[] = [];
  for (const value of flattenArgs(args)) {
    if (isFormulaError(value)) {
      return value;
    }
    if (value === null) {
      continue;
    }
    const boolean = booleanFromScalar(value, functionName);
    if (isFormulaError(boolean)) {
      return boolean;
    }
    values.push(boolean);
  }
  return values.length > 0 ? values : excelError("#VALUE!", `${functionName} expects at least one logical value`);
}

export function isBooleanValueList(value: boolean[] | ReturnType<typeof excelError>): value is boolean[] {
  return Array.isArray(value);
}
