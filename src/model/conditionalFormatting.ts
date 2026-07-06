import type { CellAddress, CellRange, ConditionalFormattingRule, FormulaValue } from "./types";

export type ConditionalFormattingSummary = {
  rule: ConditionalFormattingRule;
  type: "cellIs";
  operator: "greaterThan";
  formula: string;
  dxfId?: string;
};

export type ConditionalFormattingMatch = ConditionalFormattingSummary & {
  dxfId: string;
};

const SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

export function createGreaterThanConditionalFormattingRule(
  address: CellAddress,
  threshold: number,
  dxfId: string,
  priority: number,
): ConditionalFormattingRule {
  const formula = trimNumber(threshold);
  return {
    ranges: [{ sheetId: address.sheetId, startRow: address.row, startCol: address.col, endRow: address.row, endCol: address.col }],
    attributes: {},
    rulesXml: [
      `<cfRule type="cellIs" priority="${Math.max(1, Math.trunc(priority))}" operator="greaterThan" dxfId="${xmlEscape(dxfId)}"><formula>${xmlEscape(
        formula,
      )}</formula></cfRule>`,
    ],
  };
}

export function conditionalFormattingSummaryForCell(
  rules: ConditionalFormattingRule[],
  address: CellAddress,
): ConditionalFormattingSummary | undefined {
  for (const { rule, element } of orderedRuleElements(rules)) {
    if (!ruleContainsCell(rule, address)) {
      continue;
    }
    const parsed = parseCellIsRule(element);
    if (!parsed) {
      continue;
    }
    return {
      rule,
      type: "cellIs",
      operator: parsed.operator,
      formula: parsed.formula,
      dxfId: parsed.dxfId,
    };
  }
  return undefined;
}

export function matchingConditionalFormatForCell(
  rules: ConditionalFormattingRule[],
  address: CellAddress,
  value: FormulaValue,
): ConditionalFormattingMatch | undefined {
  const actual = numericCellValue(value);
  if (actual === undefined) {
    return undefined;
  }

  for (const { rule, element } of orderedRuleElements(rules)) {
    if (!ruleContainsCell(rule, address)) {
      continue;
    }
    const parsed = parseCellIsRule(element);
    if (!parsed?.dxfId) {
      continue;
    }
    const threshold = Number(parsed.formula);
    if (!Number.isFinite(threshold)) {
      continue;
    }
    if (parsed.operator === "greaterThan" && actual > threshold) {
      return {
        rule,
        type: "cellIs",
        operator: parsed.operator,
        formula: parsed.formula,
        dxfId: parsed.dxfId,
      };
    }
  }
  return undefined;
}

export function removeConditionalFormattingForCell(
  rules: ConditionalFormattingRule[],
  address: CellAddress,
): ConditionalFormattingRule[] {
  return rules.flatMap((rule) => {
    if (!ruleContainsCell(rule, address)) {
      return [rule];
    }
    const nextRanges = rule.ranges.flatMap((range) => removeCellFromRange(range, address));
    return nextRanges.length > 0 ? [{ ...rule, ranges: nextRanges }] : [];
  });
}

export function nextConditionalFormattingPriority(rules: ConditionalFormattingRule[]): number {
  const priorities = orderedRuleElements(rules)
    .map(({ element }) => Number(element.getAttribute("priority") ?? ""))
    .filter((value) => Number.isInteger(value) && value > 0);
  return Math.max(0, ...priorities) + 1;
}

type ParsedCellIsRule = {
  operator: "greaterThan";
  formula: string;
  dxfId?: string;
};

function orderedRuleElements(rules: ConditionalFormattingRule[]): { rule: ConditionalFormattingRule; element: Element; priority: number }[] {
  return rules
    .flatMap((rule) =>
      parseRuleElements(rule.rulesXml).map((element) => ({
        rule,
        element,
        priority: Number(element.getAttribute("priority") ?? Number.MAX_SAFE_INTEGER),
      })),
    )
    .sort((left, right) => left.priority - right.priority);
}

function parseRuleElements(rulesXml: string[]): Element[] {
  if (rulesXml.length === 0) {
    return [];
  }
  let doc: Document;
  try {
    doc = new DOMParser().parseFromString(`<root xmlns="${SPREADSHEET_NS}">${rulesXml.join("")}</root>`, "application/xml");
  } catch {
    return [];
  }
  if (doc.getElementsByTagName("parsererror").length > 0) {
    return [];
  }
  return [...doc.documentElement.children].filter((element) => element.localName === "cfRule");
}

function parseCellIsRule(element: Element): ParsedCellIsRule | undefined {
  if (element.getAttribute("type") !== "cellIs" || element.getAttribute("operator") !== "greaterThan") {
    return undefined;
  }
  const formula = firstChild(element, "formula")?.textContent?.trim();
  if (!formula) {
    return undefined;
  }
  return {
    operator: "greaterThan",
    formula,
    dxfId: element.getAttribute("dxfId") ?? undefined,
  };
}

function numericCellValue(value: FormulaValue): number | undefined {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }
  if (typeof value === "string" && value.trim() !== "") {
    const numeric = Number(value);
    return Number.isFinite(numeric) ? numeric : undefined;
  }
  return undefined;
}

function ruleContainsCell(rule: ConditionalFormattingRule, address: CellAddress): boolean {
  return rule.ranges.some(
    (range) =>
      range.sheetId === address.sheetId &&
      address.row >= range.startRow &&
      address.row <= range.endRow &&
      address.col >= range.startCol &&
      address.col <= range.endCol,
  );
}

function removeCellFromRange(range: CellRange, address: CellAddress): CellRange[] {
  if (
    range.sheetId !== address.sheetId ||
    address.row < range.startRow ||
    address.row > range.endRow ||
    address.col < range.startCol ||
    address.col > range.endCol
  ) {
    return [range];
  }

  const nextRanges: CellRange[] = [];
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

function firstChild(parent: Element, localName: string): Element | undefined {
  return [...parent.children].find((element) => element.localName === localName);
}

function trimNumber(value: number): string {
  return Number(value.toFixed(12)).toString();
}

function xmlEscape(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}
