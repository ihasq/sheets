import { normalizeRange, parseA1Reference, parseR1C1Reference, rangeSize } from "../model/addresses";
import type { CellAddress, CellRange, WorkbookModel } from "../model/types";
import { excelError } from "../model/types";
import type { BinaryOperator, FormulaAst, ReferenceStyle } from "./ast";
import { getFunction } from "./functions/registry";

type Token =
  | { type: "number"; value: string }
  | { type: "string"; value: string }
  | { type: "sheetName"; value: string }
  | { type: "r1c1"; value: string }
  | { type: "identifier"; value: string }
  | { type: "error"; value: string }
  | { type: "operator"; value: BinaryOperator | ":" | "," | ";" | "(" | ")" | "{" | "}" | "!" }
  | { type: "eof"; value: "" };

const cellReferencePattern = /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/;
const r1c1ReferencePattern = /^R(?:\[-?\d+\]|\d*)C(?:\[-?\d+\]|\d*)$/i;
const r1c1TokenPattern = /^R(?:\[-?\d+\]|\d*)C(?:\[-?\d+\]|\d*)/i;
const volatileFunctions = new Set(["NOW", "TODAY", "RAND", "RANDBETWEEN", "INDIRECT", "OFFSET"]);

export function parseFormula(
  input: string,
  sheetId: string,
  workbook?: WorkbookModel,
  baseAddress?: CellAddress,
): { ast: FormulaAst; dependencies: CellAddress[]; ranges: CellRange[]; volatile: boolean } {
  const ast = parseFormulaAst(input);
  const ranges: CellRange[] = [];
  const dependencies = collectDependencies(ast, sheetId, ranges, workbook, baseAddress);
  const volatile = containsVolatileCall(ast);
  return { ast, dependencies, ranges, volatile };
}

export function parseFormulaDependencies(input: string, sheetId: string, workbook?: WorkbookModel, baseAddress?: CellAddress): CellAddress[] {
  return parseFormula(input, sheetId, workbook, baseAddress).dependencies;
}

function parseFormulaAst(input: string): FormulaAst {
  const parser = new FormulaParser(tokenize(input.startsWith("=") ? input.slice(1) : input));
  const ast = parser.parseExpression();
  parser.expect("eof");
  return ast;
}

function tokenize(input: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < input.length) {
    const char = input[i];
    if (/\s/.test(char)) {
      i += 1;
      continue;
    }
    const comparison = /^(?:<>|<=|>=|=|<|>)/.exec(input.slice(i));
    if (comparison) {
      tokens.push({ type: "operator", value: comparison[0] as Extract<Token, { type: "operator" }>["value"] });
      i += comparison[0].length;
      continue;
    }
    if ("+-*/^&:,;(){}!".includes(char)) {
      tokens.push({ type: "operator", value: char as Extract<Token, { type: "operator" }>["value"] });
      i += 1;
      continue;
    }
    if (char === '"') {
      let value = "";
      i += 1;
      while (i < input.length) {
        if (input[i] === '"' && input[i + 1] === '"') {
          value += '"';
          i += 2;
          continue;
        }
        if (input[i] === '"') {
          i += 1;
          break;
        }
        value += input[i];
        i += 1;
      }
      tokens.push({ type: "string", value });
      continue;
    }
    if (char === "'") {
      let value = "";
      i += 1;
      while (i < input.length) {
        if (input[i] === "'" && input[i + 1] === "'") {
          value += "'";
          i += 2;
          continue;
        }
        if (input[i] === "'") {
          i += 1;
          break;
        }
        value += input[i];
        i += 1;
      }
      tokens.push({ type: "sheetName", value });
      continue;
    }
    if (char === "#") {
      const match = /^#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/.exec(input.slice(i));
      if (!match) {
        throw new Error(`Invalid formula error token near ${input.slice(i)}`);
      }
      tokens.push({ type: "error", value: match[0] });
      i += match[0].length;
      continue;
    }
    if (/[0-9.]/.test(char)) {
      const match = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/.exec(input.slice(i));
      if (!match) {
        throw new Error(`Invalid numeric token near ${input.slice(i)}`);
      }
      tokens.push({ type: "number", value: match[0] });
      i += match[0].length;
      continue;
    }
    if (/[Rr]/.test(char)) {
      const r1c1 = matchR1C1Token(input.slice(i));
      if (r1c1) {
        tokens.push({ type: "r1c1", value: r1c1 });
        i += r1c1.length;
        continue;
      }
    }
    if (/[A-Za-z_$]/.test(char)) {
      const match = /^\$?[A-Za-z_][A-Za-z0-9_.$]*/.exec(input.slice(i));
      if (!match) {
        throw new Error(`Invalid identifier near ${input.slice(i)}`);
      }
      tokens.push({ type: "identifier", value: match[0] });
      i += match[0].length;
      continue;
    }
    throw new Error(`Unexpected formula character: ${char}`);
  }
  tokens.push({ type: "eof", value: "" });
  return tokens;
}

class FormulaParser {
  private offset = 0;

  constructor(private readonly tokens: Token[]) {}

  parseExpression(): FormulaAst {
    return this.parseComparison();
  }

  expect(type: Token["type"], value?: Token["value"]): Token {
    const token = this.peek();
    if (token.type !== type || (value !== undefined && token.value !== value)) {
      throw new Error(`Expected ${value ?? type}, got ${token.value || token.type}`);
    }
    this.offset += 1;
    return token;
  }

  private parseConcat(): FormulaAst {
    let left = this.parseAddSub();
    while (this.matchOperator("&")) {
      left = { type: "binary", operator: "&", left, right: this.parseAddSub() };
    }
    return left;
  }

  private parseComparison(): FormulaAst {
    let left = this.parseConcat();
    while (true) {
      const operator = this.matchComparisonOperator();
      if (!operator) {
        return left;
      }
      left = { type: "binary", operator, left, right: this.parseConcat() };
    }
  }

  private parseAddSub(): FormulaAst {
    let left = this.parseMulDiv();
    while (true) {
      if (this.matchOperator("+")) {
        left = { type: "binary", operator: "+", left, right: this.parseMulDiv() };
      } else if (this.matchOperator("-")) {
        left = { type: "binary", operator: "-", left, right: this.parseMulDiv() };
      } else {
        return left;
      }
    }
  }

  private parseMulDiv(): FormulaAst {
    let left = this.parsePower();
    while (true) {
      if (this.matchOperator("*")) {
        left = { type: "binary", operator: "*", left, right: this.parsePower() };
      } else if (this.matchOperator("/")) {
        left = { type: "binary", operator: "/", left, right: this.parsePower() };
      } else {
        return left;
      }
    }
  }

  private parsePower(): FormulaAst {
    let left = this.parseUnary();
    while (this.matchOperator("^")) {
      left = { type: "binary", operator: "^", left, right: this.parseUnary() };
    }
    return left;
  }

  private parseUnary(): FormulaAst {
    if (this.matchOperator("+")) {
      return { type: "unary", operator: "+", argument: this.parseUnary() };
    }
    if (this.matchOperator("-")) {
      return { type: "unary", operator: "-", argument: this.parseUnary() };
    }
    return this.parsePrimary();
  }

  private parsePrimary(): FormulaAst {
    const token = this.peek();
    if (token.type === "number") {
      this.offset += 1;
      return { type: "number", value: Number(token.value) };
    }
    if (token.type === "string") {
      this.offset += 1;
      return { type: "string", value: token.value };
    }
    if (token.type === "error") {
      this.offset += 1;
      return { type: "error", value: excelError(token.value as never) };
    }
    if (this.matchOperator("{")) {
      return this.parseArrayConstant();
    }
    if (token.type === "identifier" || token.type === "sheetName" || token.type === "r1c1") {
      this.offset += 1;
      const isQualifiedReference = this.peek().type === "operator" && this.peek().value === "!";
      if (token.type === "identifier" && this.matchOperator("(")) {
        const args: FormulaAst[] = [];
        if (!this.matchOperator(")")) {
          do {
            args.push(this.parseExpression());
          } while (this.matchOperator(","));
          this.expect("operator", ")");
        }
        return { type: "call", name: token.value.toUpperCase(), args };
      }
      const normalized = token.value.toUpperCase();
      if (token.type === "identifier" && (normalized === "TRUE" || normalized === "FALSE")) {
        return { type: "boolean", value: normalized === "TRUE" };
      }
      if (isQualifiedReference || token.type === "r1c1" || (token.type === "identifier" && cellReferencePattern.test(token.value))) {
        return this.parseCellOrRange(this.parseReferenceFromLeadingToken(token));
      }
      if (token.type === "identifier" && getFunction(token.value)) {
        return { type: "call", name: token.value.toUpperCase(), args: [] };
      }
      if (token.type === "identifier") {
        return { type: "name", name: token.value };
      }
      throw new Error(`Unsupported sheet reference: ${token.value}`);
    }
    if (this.matchOperator("(")) {
      const expression = this.parseExpression();
      this.expect("operator", ")");
      return expression;
    }
    throw new Error(`Unexpected token: ${token.value || token.type}`);
  }

  private parseArrayConstant(): FormulaAst {
    const rows: FormulaAst[][] = [];
    if (this.matchOperator("}")) {
      throw new Error("Array constants must contain at least one value");
    }
    while (true) {
      const row: FormulaAst[] = [];
      do {
        row.push(this.parseExpression());
      } while (this.matchOperator(","));
      rows.push(row);

      if (this.matchOperator(";")) {
        continue;
      }
      this.expect("operator", "}");
      break;
    }

    const width = rows[0]?.length ?? 0;
    if (width === 0 || rows.some((row) => row.length !== width)) {
      throw new Error("Array constant rows must have the same number of columns");
    }
    return { type: "array", rows };
  }

  private matchOperator(value: Extract<Token, { type: "operator" }>["value"]): boolean {
    const token = this.peek();
    if (token.type === "operator" && token.value === value) {
      this.offset += 1;
      return true;
    }
    return false;
  }

  private matchComparisonOperator(): Extract<BinaryOperator, "=" | "<>" | "<" | ">" | "<=" | ">="> | null {
    const token = this.peek();
    if (token.type === "operator" && isComparisonOperator(token.value)) {
      this.offset += 1;
      return token.value;
    }
    return null;
  }

  private peek(): Token {
    return this.tokens[this.offset] ?? { type: "eof", value: "" };
  }

  private parseCellOrRange(start: { ref: string; sheetName?: string; referenceStyle: ReferenceStyle }): FormulaAst {
    if (!this.matchOperator(":")) {
      return { type: "cell", ref: start.ref, sheetName: start.sheetName, referenceStyle: start.referenceStyle };
    }
    const end = this.parseReferenceOperand(start.sheetName);
    return {
      type: "range",
      startRef: start.ref,
      endRef: end.ref,
      sheetName: start.sheetName,
      endSheetName: end.sheetName,
      startReferenceStyle: start.referenceStyle,
      endReferenceStyle: end.referenceStyle,
    };
  }

  private parseReferenceFromLeadingToken(token: Extract<Token, { type: "identifier" | "sheetName" | "r1c1" }>): { ref: string; sheetName?: string; referenceStyle: ReferenceStyle } {
    if (this.matchOperator("!")) {
      const ref = this.expectReferenceToken();
      if (!isReferenceToken(ref)) {
        throw new Error(`Invalid sheet-qualified reference: ${token.value}!${ref.value}`);
      }
      return { ref: ref.value, sheetName: token.value, referenceStyle: ref.type === "r1c1" ? "r1c1" : "a1" };
    }
    if (token.type === "identifier" && cellReferencePattern.test(token.value)) {
      return { ref: token.value, referenceStyle: "a1" };
    }
    if (token.type === "r1c1" && r1c1ReferencePattern.test(token.value)) {
      return { ref: token.value, referenceStyle: "r1c1" };
    }
    throw new Error(`Invalid reference: ${token.value}`);
  }

  private parseReferenceOperand(defaultSheetName?: string): { ref: string; sheetName?: string; referenceStyle: ReferenceStyle } {
    const token = this.peek();
    if (token.type !== "identifier" && token.type !== "sheetName" && token.type !== "r1c1") {
      throw new Error(`Expected range end reference, got ${token.value || token.type}`);
    }
    this.offset += 1;
    const parsed = this.parseReferenceFromLeadingToken(token);
    return { ref: parsed.ref, sheetName: parsed.sheetName ?? defaultSheetName, referenceStyle: parsed.referenceStyle };
  }

  private expectReferenceToken(): Extract<Token, { type: "identifier" | "r1c1" }> {
    const token = this.peek();
    if (token.type !== "identifier" && token.type !== "r1c1") {
      throw new Error(`Expected reference, got ${token.value || token.type}`);
    }
    this.offset += 1;
    return token;
  }
}

function collectDependencies(
  ast: FormulaAst,
  sheetId: string,
  ranges: CellRange[],
  workbook?: WorkbookModel,
  baseAddress?: CellAddress,
  visitedNames = new Set<string>(),
): CellAddress[] {
  const dependencies = new Map<string, CellAddress>();
  const stack = [ast];
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) {
      continue;
    }
    if (node.type === "cell") {
      const address = resolveCellReference(node.ref, sheetId, workbook, node.sheetName, node.referenceStyle ?? "a1", baseAddress);
      dependencies.set(`${address.sheetId}:${address.row}:${address.col}`, address);
      continue;
    }
    if (node.type === "range") {
      const range = normalizeRange(
        resolveCellReference(node.startRef, sheetId, workbook, node.sheetName, node.startReferenceStyle ?? "a1", baseAddress),
        resolveCellReference(node.endRef, sheetId, workbook, node.endSheetName ?? node.sheetName, node.endReferenceStyle ?? node.startReferenceStyle ?? "a1", baseAddress),
      );
      addRangeDependencies(range, ranges, dependencies);
      continue;
    }
    if (node.type === "name") {
      const target = lookupDefinedName(workbook, node.name, sheetId);
      if (!target) {
        continue;
      }
      if (typeof target === "string") {
        const key = node.name.toUpperCase();
        if (!target.startsWith("=") || visitedNames.has(key)) {
          continue;
        }
        visitedNames.add(key);
        for (const dependency of collectDependencies(parseFormulaAst(target), sheetId, ranges, workbook, baseAddress, visitedNames)) {
          dependencies.set(`${dependency.sheetId}:${dependency.row}:${dependency.col}`, dependency);
        }
        continue;
      }
      addRangeDependencies(target, ranges, dependencies);
      continue;
    }
    if (node.type === "array") {
      stack.push(...node.rows.flat());
      continue;
    }
    if (node.type === "binary") {
      stack.push(node.left, node.right);
    } else if (node.type === "unary") {
      stack.push(node.argument);
    } else if (node.type === "call") {
      stack.push(...node.args);
    }
  }
  return [...dependencies.values()];
}

function addRangeDependencies(range: CellRange, ranges: CellRange[], dependencies: Map<string, CellAddress>): void {
  ranges.push(range);
  const size = rangeSize(range);
  const maxTracked = Math.min(size, 10_000);
  let tracked = 0;
  for (let row = range.startRow; row <= range.endRow && tracked < maxTracked; row += 1) {
    for (let col = range.startCol; col <= range.endCol && tracked < maxTracked; col += 1) {
      const address = { sheetId: range.sheetId, row, col };
      dependencies.set(`${address.sheetId}:${address.row}:${address.col}`, address);
      tracked += 1;
    }
  }
}

function resolveCellReference(
  ref: string,
  currentSheetId: string,
  workbook?: WorkbookModel,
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

function resolveSheetId(currentSheetId: string, workbook?: WorkbookModel, sheetName?: string): string {
  if (!sheetName) {
    return currentSheetId;
  }
  const normalized = sheetName.toUpperCase();
  const sheet = workbook?.worksheets.find((candidate) => candidate.name.toUpperCase() === normalized || candidate.id.toUpperCase() === normalized);
  if (!sheet && workbook) {
    throw new Error(`Unknown worksheet: ${sheetName}`);
  }
  return sheet?.id ?? sheetName;
}

function lookupDefinedName(workbook: WorkbookModel | undefined, name: string, sheetId: string): CellRange | string | undefined {
  if (!workbook) {
    return undefined;
  }
  return lookupNameInMap(workbook.sheetDefinedNames.get(sheetId), name) ?? lookupNameInMap(workbook.definedNames, name);
}

function lookupNameInMap(names: Map<string, CellRange | string> | undefined, name: string): CellRange | string | undefined {
  return names?.get(name) ?? names?.get(name.toUpperCase()) ?? [...(names?.entries() ?? [])].find(([key]) => key.toUpperCase() === name.toUpperCase())?.[1];
}

function containsVolatileCall(ast: FormulaAst): boolean {
  const stack = [ast];
  while (stack.length > 0) {
    const node = stack.pop();
    if (!node) {
      continue;
    }
    if (node.type === "call") {
      if (volatileFunctions.has(node.name.toUpperCase())) {
        return true;
      }
      stack.push(...node.args);
    } else if (node.type === "binary") {
      stack.push(node.left, node.right);
    } else if (node.type === "unary") {
      stack.push(node.argument);
    } else if (node.type === "array") {
      stack.push(...node.rows.flat());
    }
  }
  return false;
}

function matchR1C1Token(input: string): string | null {
  const match = r1c1TokenPattern.exec(input);
  if (!match) {
    return null;
  }
  const next = input[match[0].length];
  if (next && /[A-Za-z0-9_.$\[]/.test(next)) {
    return null;
  }
  return match[0];
}

function isReferenceToken(token: Token): boolean {
  return (token.type === "identifier" && cellReferencePattern.test(token.value)) || (token.type === "r1c1" && r1c1ReferencePattern.test(token.value));
}

function isComparisonOperator(value: Extract<Token, { type: "operator" }>["value"]): value is Extract<BinaryOperator, "=" | "<>" | "<" | ">" | "<=" | ">="> {
  return value === "=" || value === "<>" || value === "<" || value === ">" || value === "<=" || value === ">=";
}
