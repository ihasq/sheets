import { normalizeRange, parseA1Reference, parseR1C1Reference } from "../model/addresses";
import { excelError, isFormulaError, type CalculationContext, type CellAddress, type CellRange, type FormulaScalar, type FormulaValue, type WorkbookModel } from "../model/types";
import type { BinaryOperator, FormulaAst, ReferenceStyle } from "./ast";
import { getFunction } from "./functions/registry";
import type { FunctionContext } from "./functions/types";
import { requireNumber } from "./functions/utils";
import { parseFormula } from "./parser";

export function evaluateFormulaAst(ast: FormulaAst, sheetId: string, ctx: CalculationContext): FormulaValue {
  const fnCtx: FunctionContext = { ...ctx, locale: navigator.language || "en-US" };
  const definedNameStack = new Set<string>();

  function evalNode(node: FormulaAst): FormulaValue {
    switch (node.type) {
      case "number":
      case "string":
      case "boolean":
        return node.value;
      case "error":
        return node.value;
      case "array":
        return evaluateArrayConstant(node.rows, evalNode);
      case "cell":
        try {
          return ctx.getCellValue(resolveCellReference(node.ref, sheetId, ctx.workbook, node.sheetName, node.referenceStyle ?? "a1", ctx.formulaAddress));
        } catch (error) {
          return excelError("#REF!", error instanceof Error ? error.message : "Invalid cell reference");
        }
      case "range":
        try {
          return ctx.getRangeValues(
            normalizeRange(
              resolveCellReference(node.startRef, sheetId, ctx.workbook, node.sheetName, node.startReferenceStyle ?? "a1", ctx.formulaAddress),
              resolveCellReference(
                node.endRef,
                sheetId,
                ctx.workbook,
                node.endSheetName ?? node.sheetName,
                node.endReferenceStyle ?? node.startReferenceStyle ?? "a1",
                ctx.formulaAddress,
              ),
            ),
          );
        } catch (error) {
          return excelError("#REF!", error instanceof Error ? error.message : "Invalid range reference");
        }
      case "name":
        return evaluateDefinedName(node.name);
      case "unary": {
        const value = evalNode(node.argument);
        if (Array.isArray(value) || isFormulaError(value)) {
          return Array.isArray(value) ? excelError("#VALUE!", "Unary operators require scalar values") : value;
        }
        const number = requireNumber(value);
        if (isFormulaError(number)) {
          return number;
        }
        return node.operator === "-" ? -number : number;
      }
      case "binary": {
        const left = evalNode(node.left);
        const right = evalNode(node.right);
        return evaluateBinary(node.operator, left, right);
      }
      case "call": {
        const module = getFunction(node.name);
        if (!module) {
          return excelError("#NAME?", `Unsupported function: ${node.name}`);
        }
        return module.evaluate(node.args.map(evalNode), fnCtx);
      }
    }
  }

  function evaluateDefinedName(name: string): FormulaValue {
    const target = lookupDefinedName(ctx.workbook, name, sheetId);
    if (!target) {
      return excelError("#NAME?", `Unknown defined name: ${name}`);
    }
    if (typeof target !== "string") {
      const values = ctx.getRangeValues(target);
      return isSingleCellRange(target) ? values[0]?.[0] ?? null : values;
    }
    if (!target.startsWith("=")) {
      return literalDefinedNameValue(target);
    }
    const key = name.toUpperCase();
    if (definedNameStack.has(key)) {
      return excelError("#CALC!", `Circular defined name: ${name}`);
    }
    definedNameStack.add(key);
    const parsed = parseFormula(target, sheetId, ctx.workbook, ctx.formulaAddress);
    const value = evalNode(parsed.ast);
    definedNameStack.delete(key);
    return value;
  }

  return evalNode(ast);
}

function resolveCellReference(
  ref: string,
  currentSheetId: string,
  workbook: WorkbookModel,
  sheetName?: string,
  referenceStyle: ReferenceStyle = "a1",
  baseAddress?: CellAddress,
): CellAddress {
  const targetSheetId = resolveSheetId(currentSheetId, workbook, sheetName);
  if (referenceStyle === "r1c1") {
    return parseR1C1Reference(ref, baseAddress ?? { sheetId: currentSheetId, row: 1, col: 1 }, targetSheetId);
  }
  return parseA1Reference(ref, targetSheetId);
}

function resolveSheetId(currentSheetId: string, workbook: WorkbookModel, sheetName?: string): string {
  if (!sheetName) {
    return currentSheetId;
  }
  const normalized = sheetName.toUpperCase();
  const sheet = workbook.worksheets.find((candidate) => candidate.name.toUpperCase() === normalized || candidate.id.toUpperCase() === normalized);
  if (!sheet) {
    throw new Error(`Unknown worksheet: ${sheetName}`);
  }
  return sheet.id;
}

function lookupDefinedName(workbook: WorkbookModel, name: string, sheetId: string): CellRange | string | undefined {
  return lookupNameInMap(workbook.sheetDefinedNames.get(sheetId), name) ?? lookupNameInMap(workbook.definedNames, name);
}

function lookupNameInMap(names: Map<string, CellRange | string> | undefined, name: string): CellRange | string | undefined {
  return names?.get(name) ?? names?.get(name.toUpperCase()) ?? [...(names?.entries() ?? [])].find(([key]) => key.toUpperCase() === name.toUpperCase())?.[1];
}

function isSingleCellRange(range: CellRange): boolean {
  return range.startRow === range.endRow && range.startCol === range.endCol;
}

function literalDefinedNameValue(value: string): FormulaScalar {
  const trimmed = value.trim();
  if (trimmed === "") {
    return null;
  }
  if (/^(?:true|false)$/i.test(trimmed)) {
    return /^true$/i.test(trimmed);
  }
  const number = Number(trimmed);
  return Number.isFinite(number) ? number : value;
}

function evaluateArrayConstant(rows: FormulaAst[][], evalNode: (node: FormulaAst) => FormulaValue): FormulaValue {
  const evaluated: FormulaScalar[][] = [];
  for (const row of rows) {
    const values: FormulaScalar[] = [];
    for (const node of row) {
      const value = evalNode(node);
      if (Array.isArray(value)) {
        return excelError("#VALUE!", "Nested arrays are not supported in array constants");
      }
      values.push(value);
    }
    evaluated.push(values);
  }
  return evaluated;
}

function evaluateBinary(operator: BinaryOperator, left: FormulaValue, right: FormulaValue): FormulaValue {
  if (isFormulaError(left)) {
    return left;
  }
  if (isFormulaError(right)) {
    return right;
  }
  if (Array.isArray(left) || Array.isArray(right)) {
    return excelError("#VALUE!", "Array arithmetic is not implemented in this slice");
  }
  if (operator === "&") {
    return scalarForConcat(left) + scalarForConcat(right);
  }
  if (isComparisonOperator(operator)) {
    return compareScalars(operator, left, right);
  }

  const leftNumber = requireNumber(left);
  if (isFormulaError(leftNumber)) {
    return leftNumber;
  }
  const rightNumber = requireNumber(right);
  if (isFormulaError(rightNumber)) {
    return rightNumber;
  }

  switch (operator) {
    case "+":
      return leftNumber + rightNumber;
    case "-":
      return leftNumber - rightNumber;
    case "*":
      return leftNumber * rightNumber;
    case "/":
      return rightNumber === 0 ? excelError("#DIV/0!", "Division by zero") : leftNumber / rightNumber;
    case "^":
      return leftNumber ** rightNumber;
  }
}

function isComparisonOperator(operator: BinaryOperator): operator is "=" | "<>" | "<" | ">" | "<=" | ">=" {
  return operator === "=" || operator === "<>" || operator === "<" || operator === ">" || operator === "<=" || operator === ">=";
}

function compareScalars(operator: "=" | "<>" | "<" | ">" | "<=" | ">=", left: FormulaScalar, right: FormulaScalar): boolean {
  const comparison = compareScalarOrder(left, right);
  switch (operator) {
    case "=":
      return comparison === 0;
    case "<>":
      return comparison !== 0;
    case "<":
      return comparison < 0;
    case ">":
      return comparison > 0;
    case "<=":
      return comparison <= 0;
    case ">=":
      return comparison >= 0;
  }
}

function compareScalarOrder(left: FormulaScalar, right: FormulaScalar): number {
  if (typeof left === "number" && typeof right === "number") {
    return Math.sign(left - right);
  }
  if (typeof left === "boolean" && typeof right === "boolean") {
    return Number(left) - Number(right);
  }
  const leftText = scalarForConcat(left).toUpperCase();
  const rightText = scalarForConcat(right).toUpperCase();
  if (leftText === rightText) {
    return 0;
  }
  return leftText < rightText ? -1 : 1;
}

function scalarForConcat(value: FormulaScalar): string {
  if (value === null) {
    return "";
  }
  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }
  if (typeof value === "object") {
    return value.code;
  }
  return String(value);
}
