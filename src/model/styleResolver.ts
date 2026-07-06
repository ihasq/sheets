import { isFormulaError, scalarToDisplay, type FormulaValue } from "./types";

export type ResolvedCellStyle = {
  fillColor?: string;
  textColor?: string;
  fontWeight?: "bold";
  fontStyle?: "italic";
  textDecoration?: "underline";
  numberFormat?: string;
  horizontalAlign?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  wrapText?: boolean;
  border?: ResolvedCellBorder;
};

export type CellBorderEdge = "top" | "right" | "bottom" | "left";

export type ResolvedBorderStyle = {
  color: string;
  width: number;
  dash?: string;
  style: string;
};

type FontStyle = Pick<ResolvedCellStyle, "textColor" | "fontWeight" | "fontStyle" | "textDecoration">;
type FillStyle = Pick<ResolvedCellStyle, "fillColor">;
type ResolvedCellBorder = Partial<Record<CellBorderEdge, ResolvedBorderStyle>>;

const indexedColors = new Map<string, string>([
  ["0", "#000000"],
  ["1", "#FFFFFF"],
  ["2", "#FF0000"],
  ["3", "#00FF00"],
  ["4", "#0000FF"],
  ["5", "#FFFF00"],
  ["6", "#FF00FF"],
  ["7", "#00FFFF"],
  ["8", "#000000"],
  ["9", "#FFFFFF"],
  ["10", "#FF0000"],
  ["11", "#00FF00"],
  ["12", "#0000FF"],
  ["13", "#FFFF00"],
  ["14", "#FF00FF"],
  ["15", "#00FFFF"],
  ["16", "#800000"],
  ["17", "#008000"],
  ["18", "#000080"],
  ["19", "#808000"],
  ["20", "#800080"],
  ["21", "#008080"],
  ["22", "#C0C0C0"],
  ["23", "#808080"],
  ["64", "#000000"],
]);

const builtInNumberFormats = new Map<string, string>([
  ["1", "0"],
  ["2", "0.00"],
  ["3", "#,##0"],
  ["4", "#,##0.00"],
  ["9", "0%"],
  ["10", "0.00%"],
  ["11", "0.00E+00"],
  ["14", "m/d/yy"],
  ["15", "d-mmm-yy"],
  ["16", "d-mmm"],
  ["17", "mmm-yy"],
  ["18", "h:mm AM/PM"],
  ["19", "h:mm:ss AM/PM"],
  ["20", "h:mm"],
  ["21", "h:mm:ss"],
  ["22", "m/d/yy h:mm"],
  ["37", "#,##0 ;(#,##0)"],
  ["38", "#,##0 ;[Red](#,##0)"],
  ["39", "#,##0.00;(#,##0.00)"],
  ["40", "#,##0.00;[Red](#,##0.00)"],
  ["44", '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)'],
  ["49", "@"],
]);

export function createCellStyleResolver(sourceXml?: string): (styleId?: string) => ResolvedCellStyle | undefined {
  const cellStyles = parseStylesheet(sourceXml);
  return (styleId?: string) => {
    if (!styleId) {
      return undefined;
    }
    const index = Number(styleId);
    if (!Number.isInteger(index) || index < 0) {
      return undefined;
    }
    return cellStyles[index];
  };
}

export function createDifferentialStyleResolver(sourceXml?: string): (dxfId?: string) => ResolvedCellStyle | undefined {
  const differentialStyles = parseDifferentialStylesheet(sourceXml);
  return (dxfId?: string) => {
    if (!dxfId) {
      return undefined;
    }
    const index = Number(dxfId);
    if (!Number.isInteger(index) || index < 0) {
      return undefined;
    }
    return differentialStyles[index];
  };
}

export function mergeResolvedCellStyles(...styles: (ResolvedCellStyle | undefined)[]): ResolvedCellStyle | undefined {
  const merged: ResolvedCellStyle = {};
  for (const style of styles) {
    if (!style) {
      continue;
    }
    const border = style.border ? { ...merged.border, ...style.border } : merged.border;
    Object.assign(merged, style);
    if (border) {
      merged.border = border;
    }
  }
  return Object.keys(merged).length > 0 ? merged : undefined;
}

export function parseStylesheet(sourceXml?: string): ResolvedCellStyle[] {
  if (!sourceXml) {
    return [];
  }
  const styleSheet = parseStylesheetRoot(sourceXml);
  if (!styleSheet) {
    return [];
  }

  const fonts = children(firstChild(styleSheet, "fonts"), "font").map(parseFont);
  const fills = children(firstChild(styleSheet, "fills"), "fill").map(parseFill);
  const borders = children(firstChild(styleSheet, "borders"), "border").map(parseBorder);
  const numberFormats = parseNumberFormats(styleSheet);
  return children(firstChild(styleSheet, "cellXfs"), "xf").map((xf) => {
    const fontId = numberAttribute(xf, "fontId");
    const fillId = numberAttribute(xf, "fillId");
    const borderId = numberAttribute(xf, "borderId");
    const numFmtId = xf.getAttribute("numFmtId") ?? "";
    const numberFormat = numberFormats.get(numFmtId);
    return compactStyle({
      ...(fillId !== undefined ? fills[fillId] : undefined),
      ...(fontId !== undefined ? fonts[fontId] : undefined),
      ...parseAlignment(firstChild(xf, "alignment")),
      border: borderId !== undefined ? borders[borderId] : undefined,
      numberFormat,
    });
  });
}

export function parseDifferentialStylesheet(sourceXml?: string): ResolvedCellStyle[] {
  if (!sourceXml) {
    return [];
  }
  const styleSheet = parseStylesheetRoot(sourceXml);
  if (!styleSheet) {
    return [];
  }

  return children(firstChild(styleSheet, "dxfs"), "dxf").map((dxf) => {
    const font = firstChild(dxf, "font");
    const fill = firstChild(dxf, "fill");
    const border = firstChild(dxf, "border");
    const numFmt = firstChild(dxf, "numFmt");
    return compactStyle({
      ...(fill ? parseFill(fill) : undefined),
      ...(font ? parseFont(font) : undefined),
      ...parseAlignment(firstChild(dxf, "alignment")),
      border: border ? parseBorder(border) : undefined,
      numberFormat: numFmt?.getAttribute("formatCode") ?? undefined,
    });
  });
}

export function formatCellDisplay(value: FormulaValue, style?: ResolvedCellStyle, dateSystem: "1900" | "1904" = "1900"): string {
  if (!style?.numberFormat || Array.isArray(value) || isFormulaError(value) || value === null || typeof value === "boolean") {
    return scalarToDisplay(value);
  }
  if (typeof value === "string") {
    return value;
  }
  const format = style.numberFormat;
  if (isTextFormat(format)) {
    return scalarToDisplay(value);
  }
  if (isDateTimeFormat(format)) {
    return formatDateTime(value, format, dateSystem);
  }
  if (format.includes("%")) {
    return `${formatNumber(value * 100, decimalPlaces(format), false)}%`;
  }
  if (format.includes("$")) {
    return formatCurrency(value, decimalPlaces(format));
  }
  if (isDecimalFormat(format)) {
    return formatNumber(value, decimalPlaces(format), format.includes(","));
  }
  return scalarToDisplay(value);
}

function parseFont(font: Element): FontStyle {
  const color = colorToCss(firstChild(font, "color"));
  return compactStyle({
    textColor: color,
    fontWeight: firstChild(font, "b") ? "bold" : undefined,
    fontStyle: firstChild(font, "i") ? "italic" : undefined,
    textDecoration: firstChild(font, "u") ? "underline" : undefined,
  });
}

function parseFill(fill: Element): FillStyle {
  const patternFill = firstChild(fill, "patternFill");
  if (!patternFill) {
    return {};
  }
  const patternType = patternFill.getAttribute("patternType") ?? "none";
  if (patternType === "none" || patternType === "gray125") {
    return {};
  }
  return compactStyle({
    fillColor: colorToCss(firstChild(patternFill, "fgColor")) ?? colorToCss(firstChild(patternFill, "bgColor")),
  });
}

function parseBorder(border: Element): ResolvedCellBorder | undefined {
  const result: ResolvedCellBorder = {};
  for (const edge of ["left", "right", "top", "bottom"] as const) {
    const side = firstChild(border, edge);
    const style = side?.getAttribute("style");
    if (!side || !style || style === "none") {
      continue;
    }
    result[edge] = {
      color: colorToCss(firstChild(side, "color")) ?? "#111827",
      width: borderWidth(style),
      dash: borderDash(style),
      style,
    };
  }
  return Object.keys(result).length > 0 ? result : undefined;
}

function parseAlignment(alignment?: Element): Pick<ResolvedCellStyle, "horizontalAlign" | "verticalAlign" | "wrapText"> {
  if (!alignment) {
    return {};
  }
  const horizontal = alignment.getAttribute("horizontal");
  const vertical = alignment.getAttribute("vertical");
  return compactStyle({
    horizontalAlign: horizontal === "center" || horizontal === "right" || horizontal === "left" ? horizontal : undefined,
    verticalAlign: vertical === "top" ? "top" : vertical === "bottom" ? "bottom" : vertical === "center" ? "middle" : undefined,
    wrapText: truthyXml(alignment.getAttribute("wrapText")) ? true : undefined,
  });
}

function parseNumberFormats(styleSheet: Element): Map<string, string> {
  const formats = new Map(builtInNumberFormats);
  for (const numFmt of children(firstChild(styleSheet, "numFmts"), "numFmt")) {
    const id = numFmt.getAttribute("numFmtId");
    const code = numFmt.getAttribute("formatCode");
    if (id && code) {
      formats.set(id, code);
    }
  }
  return formats;
}

function truthyXml(value: string | null): boolean {
  return value === "1" || value === "true";
}

function parseStylesheetRoot(sourceXml: string): Element | undefined {
  let doc: Document;
  try {
    doc = new DOMParser().parseFromString(sourceXml, "application/xml");
  } catch {
    return undefined;
  }
  if (doc.getElementsByTagName("parsererror").length > 0) {
    return undefined;
  }
  return doc.documentElement.localName === "styleSheet" ? doc.documentElement : firstDescendant(doc, "styleSheet");
}

function colorToCss(color?: Element | null): string | undefined {
  if (!color) {
    return undefined;
  }
  const rgb = color.getAttribute("rgb");
  if (rgb && /^[\da-f]{8}$/i.test(rgb)) {
    return `#${rgb.slice(2).toUpperCase()}`;
  }
  if (rgb && /^[\da-f]{6}$/i.test(rgb)) {
    return `#${rgb.toUpperCase()}`;
  }
  const indexed = color.getAttribute("indexed");
  return indexed ? indexedColors.get(indexed) : undefined;
}

function borderWidth(style: string): number {
  if (style.includes("hair")) {
    return 0.5;
  }
  if (style.includes("thick") || style === "double") {
    return 3;
  }
  if (style.includes("medium")) {
    return 2;
  }
  return 1;
}

function borderDash(style: string): string | undefined {
  if (style.includes("DashDotDot")) {
    return "6 2 1 2 1 2";
  }
  if (style.includes("DashDot")) {
    return "6 2 1 2";
  }
  if (style.includes("Dashed") || style === "dashed") {
    return "5 3";
  }
  if (style.includes("Dotted") || style === "dotted") {
    return "1 2";
  }
  return undefined;
}

function numberAttribute(element: Element, name: string): number | undefined {
  const value = Number(element.getAttribute(name) ?? "");
  return Number.isInteger(value) && value >= 0 ? value : undefined;
}

function isTextFormat(format: string): boolean {
  return format.trim() === "@";
}

function isDateTimeFormat(format: string): boolean {
  const stripped = stripQuotedAndEscaped(format).toLowerCase();
  return /(^|[^a-z])([dmyhs])/.test(stripped) && !stripped.includes("%");
}

function isDecimalFormat(format: string): boolean {
  return /[0#?]/.test(stripQuotedAndEscaped(format));
}

function decimalPlaces(format: string): number {
  const firstSection = stripQuotedAndEscaped(format).split(";")[0] ?? format;
  const decimal = firstSection.match(/\.([0#?]+)/);
  return decimal ? decimal[1].length : 0;
}

function stripQuotedAndEscaped(format: string): string {
  return format
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[[^\]]*]/g, "");
}

function formatNumber(value: number, decimals: number, thousands: boolean): string {
  return value.toLocaleString("en-US", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
    useGrouping: thousands,
  });
}

function formatCurrency(value: number, decimals: number): string {
  const formatted = `$${formatNumber(Math.abs(value), decimals, true)}`;
  return value < 0 ? `-${formatted}` : formatted;
}

function formatDateTime(serial: number, format: string, dateSystem: "1900" | "1904"): string {
  const date = excelSerialToDate(serial, dateSystem);
  const month = date.getUTCMonth() + 1;
  const day = date.getUTCDate();
  const year = date.getUTCFullYear();
  const hour = date.getUTCHours();
  const minute = date.getUTCMinutes();
  const second = date.getUTCSeconds();
  const formatLower = format.toLowerCase();
  const datePart = formatLower.includes("yy") || formatLower.includes("d") || /(^|[^a-z])m($|[^a-z])/.test(formatLower)
    ? `${month}/${day}/${String(year).slice(-2)}`
    : "";
  const timePart = formatLower.includes("h:mm:ss")
    ? `${hour}:${pad2(minute)}:${pad2(second)}`
    : formatLower.includes("h:mm")
      ? `${hour}:${pad2(minute)}`
      : "";
  return [datePart, timePart].filter(Boolean).join(" ") || scalarToDisplay(serial);
}

function excelSerialToDate(serial: number, dateSystem: "1900" | "1904"): Date {
  const wholeDays = Math.trunc(serial);
  const fraction = serial - wholeDays;
  const milliseconds = Math.round(fraction * 86_400_000);
  if (dateSystem === "1904") {
    return new Date(Date.UTC(1904, 0, 1 + wholeDays) + milliseconds);
  }
  const dayOffset = wholeDays >= 60 ? wholeDays - 1 : wholeDays;
  return new Date(Date.UTC(1899, 11, 31 + dayOffset) + milliseconds);
}

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

function firstDescendant(parent: Document | Element, localName: string): Element | undefined {
  return [...parent.getElementsByTagName("*")].find((element) => element.localName === localName);
}

function firstChild(parent: Element | undefined, localName: string): Element | undefined {
  return children(parent, localName)[0];
}

function children(parent: Element | undefined, localName: string): Element[] {
  if (!parent) {
    return [];
  }
  return [...parent.children].filter((element) => element.localName === localName);
}

function compactStyle<T extends ResolvedCellStyle>(style: T): T {
  return Object.fromEntries(Object.entries(style).filter(([, value]) => value !== undefined)) as T;
}
