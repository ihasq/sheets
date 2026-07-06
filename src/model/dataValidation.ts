import { toA1 } from "./addresses";
import type { CellAddress, DataValidationRule } from "./types";

export type ListValidationSummary = {
  rule: DataValidationRule;
  values: string[];
};

export type NumberValidationKind = "decimal" | "whole";

export type NumberValidationSummary = {
  rule: DataValidationRule;
  kind: NumberValidationKind;
  operator: "between";
  minimum: number;
  maximum: number;
};

export type DataValidationSummary =
  | {
      type: "list";
      values: string[];
      formula1?: string;
    }
  | {
      type: NumberValidationKind;
      operator: "between";
      minimum: number;
      maximum: number;
      formula1?: string;
      formula2?: string;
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

export function createNumberBetweenDataValidationRule(
  address: CellAddress,
  kind: NumberValidationKind,
  minimum: number,
  maximum: number,
): DataValidationRule {
  return {
    ranges: [{ sheetId: address.sheetId, startRow: address.row, startCol: address.col, endRow: address.row, endCol: address.col }],
    attributes: {
      type: kind,
      operator: "between",
      allowBlank: "1",
      showErrorMessage: "1",
      errorStyle: "stop",
    },
    formula1: trimNumber(minimum),
    formula2: trimNumber(maximum),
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

export function numberValidationForCell(rules: DataValidationRule[], address: CellAddress): NumberValidationSummary | undefined {
  const rule = rules.find(
    (candidate) =>
      (candidate.attributes.type === "decimal" || candidate.attributes.type === "whole") &&
      candidate.attributes.operator === "between" &&
      ruleContainsCell(candidate, address),
  );
  if (!rule) {
    return undefined;
  }
  const minimum = Number(rule.formula1);
  const maximum = Number(rule.formula2);
  if (!Number.isFinite(minimum) || !Number.isFinite(maximum)) {
    return undefined;
  }
  return {
    rule,
    kind: rule.attributes.type === "whole" ? "whole" : "decimal",
    operator: "between",
    minimum,
    maximum,
  };
}

export function validationSummaryForCell(rules: DataValidationRule[], address: CellAddress): DataValidationSummary | undefined {
  const listValidation = listValidationForCell(rules, address);
  if (listValidation) {
    return {
      type: "list",
      values: listValidation.values,
      formula1: listValidation.rule.formula1,
    };
  }
  const numberValidation = numberValidationForCell(rules, address);
  if (numberValidation) {
    return {
      type: numberValidation.kind,
      operator: numberValidation.operator,
      minimum: numberValidation.minimum,
      maximum: numberValidation.maximum,
      formula1: numberValidation.rule.formula1,
      formula2: numberValidation.rule.formula2,
    };
  }
  return undefined;
}

export function validateCellInput(rules: DataValidationRule[], address: CellAddress, raw: string): ValidationResult {
  const listValidation = listValidationForCell(rules, address);
  if (listValidation) {
    return validateListInput(listValidation, address, raw);
  }

  const numberValidation = numberValidationForCell(rules, address);
  if (numberValidation) {
    return validateNumberInput(numberValidation, address, raw);
  }

  return { valid: true };
}

function validateListInput(listValidation: ListValidationSummary, address: CellAddress, raw: string): ValidationResult {
  if (raw === "") {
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

function validateNumberInput(numberValidation: NumberValidationSummary, address: CellAddress, raw: string): ValidationResult {
  if (raw === "") {
    return { valid: true };
  }
  const value = Number(raw);
  const integerValid = numberValidation.kind !== "whole" || Number.isInteger(value);
  if (Number.isFinite(value) && integerValid && value >= numberValidation.minimum && value <= numberValidation.maximum) {
    return { valid: true, rule: numberValidation.rule };
  }
  const label = numberValidation.kind === "whole" ? "whole number" : "decimal";
  return {
    valid: false,
    rule: numberValidation.rule,
    message: `Invalid value for ${toA1(address)}. Enter a ${label} between ${trimNumber(numberValidation.minimum)} and ${trimNumber(numberValidation.maximum)}`,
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

function trimNumber(value: number): string {
  return Number(value.toFixed(12)).toString();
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
