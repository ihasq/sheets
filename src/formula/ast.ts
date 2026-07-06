import type { CellRange, FormulaScalar } from "../model/types";

export type ReferenceStyle = "a1" | "r1c1";
export type BinaryOperator = "+" | "-" | "*" | "/" | "^" | "&" | "=" | "<>" | "<" | ">" | "<=" | ">=";

export type FormulaAst =
  | { type: "number"; value: number }
  | { type: "string"; value: string }
  | { type: "boolean"; value: boolean }
  | { type: "error"; value: FormulaScalar }
  | { type: "array"; rows: FormulaAst[][] }
  | { type: "cell"; ref: string; sheetName?: string; referenceStyle?: ReferenceStyle }
  | { type: "range"; startRef: string; endRef: string; sheetName?: string; endSheetName?: string; startReferenceStyle?: ReferenceStyle; endReferenceStyle?: ReferenceStyle }
  | { type: "name"; name: string }
  | { type: "unary"; operator: "+" | "-"; argument: FormulaAst }
  | { type: "binary"; operator: BinaryOperator; left: FormulaAst; right: FormulaAst }
  | { type: "call"; name: string; args: FormulaAst[] };

export type ParsedFormula = {
  ast: FormulaAst;
  ranges: CellRange[];
  volatile: boolean;
};
