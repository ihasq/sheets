import { toA1 } from "./addresses";
import type { CellAddress, DataValidationRule } from "./types";

export type ListValidationSummary = {
  rule: DataValidationRule;
  values: string[];
};

export type ValidationResult = {
  valid: boolean;
  message?: string;
  rule?: DataValidationRule;
};

export function createListDataValidationRule(address: CellAddress, values: string[]): DataValidationRule {
  return {
    ranges: [{ sheetId: address.sheetId, startRow: address.row, startCol: address.col, endRow: address.row, endCol: address.col }],
    attributes: {
      type: "list",
      allowBlank: "1",
      showErrorMessage: "1",
      errorStyle: "stop",
    },
    formula1: quoteListFormula(values),
  };
}

export function listValidationForCell(rules: DataValidationRule[], address: CellAddress): ListValidationSummary | undefined {
  const rule = rules.find((candidate) => candidate.attributes.type === "list" && ruleContainsCell(candidate, address));
  if (!rule) {
    return undefined;
  }
  return {
    rule,
    values: parseListFormula(rule.formula1 ?? ""),
  };
}

export function validateCellInput(rules: DataValidationRule[], address: CellAddress, raw: string): ValidationResult {
  const listValidation = listValidationForCell(rules, address);
  if (!listValidation || raw === "") {
    return { valid: true };
  }
  if (listValidation.values.length === 0) {
    return { valid: true };
  }
  if (listValidation.values.includes(raw)) {
    return { valid: true, rule: listValidation.rule };
  }
  return {
    valid: false,
    rule: listValidation.rule,
    message: `Invalid value for ${toA1(address)}. Choose: ${listValidation.values.join(", ")}`,
  };
}

export function removeValidationForCell(rules: DataValidationRule[], address: CellAddress): DataValidationRule[] {
  return rules.flatMap((rule) => {
    if (!ruleContainsCell(rule, address)) {
      return [rule];
    }
    const nextRanges = rule.ranges.flatMap((range) => removeCellFromRange(range, address));
    return nextRanges.length > 0 ? [{ ...rule, ranges: nextRanges }] : [];
  });
}

export function parseListFormula(formula: string): string[] {
  const trimmed = formula.trim();
  const unquoted = trimmed.startsWith('"') && trimmed.endsWith('"') ? trimmed.slice(1, -1).replace(/""/g, '"') : trimmed;
  return unquoted
    .split(",")
    .map((value) => value.trim())
    .filter(Boolean);
}

function quoteListFormula(values: string[]): string {
  return `"${values.map((value) => value.replace(/"/g, '""')).join(",")}"`;
}

function ruleContainsCell(rule: DataValidationRule, address: CellAddress): boolean {
  return rule.ranges.some(
    (range) =>
      range.sheetId === address.sheetId &&
      address.row >= range.startRow &&
      address.row <= range.endRow &&
      address.col >= range.startCol &&
      address.col <= range.endCol,
  );
}

function removeCellFromRange(range: DataValidationRule["ranges"][number], address: CellAddress): DataValidationRule["ranges"] {
  if (
    range.sheetId !== address.sheetId ||
    address.row < range.startRow ||
    address.row > range.endRow ||
    address.col < range.startCol ||
    address.col > range.endCol
  ) {
    return [range];
  }

  const nextRanges: DataValidationRule["ranges"] = [];
  if (address.row > range.startRow) {
    nextRanges.push({ ...range, endRow: address.row - 1 });
  }
  if (address.row < range.endRow) {
    nextRanges.push({ ...range, startRow: address.row + 1 });
  }
  if (address.col > range.startCol) {
    nextRanges.push({ ...range, startRow: address.row, endRow: address.row, endCol: address.col - 1 });
  }
  if (address.col < range.endCol) {
    nextRanges.push({ ...range, startRow: address.row, endRow: address.row, startCol: address.col + 1 });
  }
  return nextRanges;
}
