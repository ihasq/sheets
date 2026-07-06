export type NumberFormatPreset = "general" | "number" | "integer" | "percent" | "currency" | "date" | "text";

export type NumberFormatPresetDefinition = {
  id: NumberFormatPreset;
  label: string;
  numFmtId: string;
  displayCode: string;
};

export type DifferentialFormatDefinition = {
  fillColor?: string;
  textColor?: string;
};

export type CellAlignmentDefinition = {
  horizontal?: "left" | "center" | "right";
  vertical?: "top" | "middle" | "bottom";
  wrapText?: boolean;
};

export const numberFormatPresets: NumberFormatPresetDefinition[] = [
  { id: "general", label: "General", numFmtId: "0", displayCode: "General" },
  { id: "number", label: "Number", numFmtId: "2", displayCode: "0.00" },
  { id: "integer", label: "Integer", numFmtId: "1", displayCode: "0" },
  { id: "percent", label: "Percentage", numFmtId: "10", displayCode: "0.00%" },
  { id: "currency", label: "Currency", numFmtId: "44", displayCode: "$#,##0.00" },
  { id: "date", label: "Date", numFmtId: "14", displayCode: "m/d/yy" },
  { id: "text", label: "Text", numFmtId: "49", displayCode: "@" },
];

const SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

export function appendNumberFormatStyle(
  sourceXml: string | undefined,
  baseStyleId: string | undefined,
  presetId: NumberFormatPreset,
): { sourceXml: string; styleId: string; preset: NumberFormatPresetDefinition } {
  const preset = numberFormatPresets.find((candidate) => candidate.id === presetId) ?? numberFormatPresets[0];
  const doc = parseStylesheetXml(sourceXml);
  const styleSheet = doc.documentElement;
  const cellXfs = ensureChild(styleSheet, "cellXfs");
  const xfs = children(cellXfs, "xf");
  const baseIndex = baseStyleId && /^\d+$/.test(baseStyleId) ? Number(baseStyleId) : 0;
  const baseXf = xfs[baseIndex] ?? xfs[0] ?? createDefaultXf(doc);
  if (xfs.length === 0) {
    cellXfs.appendChild(baseXf);
  }

  const nextXf = baseXf.cloneNode(true) as Element;
  normalizeXf(nextXf);
  nextXf.setAttribute("numFmtId", preset.numFmtId);
  if (preset.numFmtId === "0") {
    nextXf.removeAttribute("applyNumberFormat");
  } else {
    nextXf.setAttribute("applyNumberFormat", "1");
  }

  const existingIndex = findEquivalentXf(xfs, nextXf);
  if (existingIndex >= 0) {
    return {
      sourceXml: new XMLSerializer().serializeToString(doc),
      styleId: String(existingIndex),
      preset,
    };
  }

  cellXfs.appendChild(nextXf);
  cellXfs.setAttribute("count", String(children(cellXfs, "xf").length));
  return {
    sourceXml: new XMLSerializer().serializeToString(doc),
    styleId: String(children(cellXfs, "xf").length - 1),
    preset,
  };
}

export function appendDifferentialFormat(
  sourceXml: string | undefined,
  definition: DifferentialFormatDefinition,
): { sourceXml: string; dxfId: string } {
  const doc = parseStylesheetXml(sourceXml);
  const styleSheet = doc.documentElement;
  const dxfs = ensureChild(styleSheet, "dxfs");
  const dxf = createDifferentialFormatElement(doc, definition);
  const existingIndex = children(dxfs, "dxf").findIndex((candidate) => elementKey(candidate) === elementKey(dxf));
  if (existingIndex >= 0) {
    return {
      sourceXml: new XMLSerializer().serializeToString(doc),
      dxfId: String(existingIndex),
    };
  }

  dxfs.appendChild(dxf);
  dxfs.setAttribute("count", String(children(dxfs, "dxf").length));
  return {
    sourceXml: new XMLSerializer().serializeToString(doc),
    dxfId: String(children(dxfs, "dxf").length - 1),
  };
}

export function appendAlignmentStyle(
  sourceXml: string | undefined,
  baseStyleId: string | undefined,
  alignment: CellAlignmentDefinition,
): { sourceXml: string; styleId: string } {
  const doc = parseStylesheetXml(sourceXml);
  const styleSheet = doc.documentElement;
  const cellXfs = ensureChild(styleSheet, "cellXfs");
  const xfs = children(cellXfs, "xf");
  const baseIndex = baseStyleId && /^\d+$/.test(baseStyleId) ? Number(baseStyleId) : 0;
  const baseXf = xfs[baseIndex] ?? xfs[0] ?? createDefaultXf(doc);
  if (xfs.length === 0) {
    cellXfs.appendChild(baseXf);
  }

  const nextXf = baseXf.cloneNode(true) as Element;
  normalizeXf(nextXf);
  applyAlignment(nextXf, alignment);

  const existingIndex = findEquivalentXf(xfs, nextXf);
  if (existingIndex >= 0) {
    return {
      sourceXml: new XMLSerializer().serializeToString(doc),
      styleId: String(existingIndex),
    };
  }

  cellXfs.appendChild(nextXf);
  cellXfs.setAttribute("count", String(children(cellXfs, "xf").length));
  return {
    sourceXml: new XMLSerializer().serializeToString(doc),
    styleId: String(children(cellXfs, "xf").length - 1),
  };
}

function parseStylesheetXml(sourceXml?: string): Document {
  if (sourceXml) {
    try {
      const doc = new DOMParser().parseFromString(sourceXml, "application/xml");
      const parserError = doc.getElementsByTagName("parsererror").length > 0;
      if (!parserError && doc.documentElement.localName === "styleSheet") {
        ensureBaseCollections(doc.documentElement);
        return doc;
      }
    } catch {
      // Fall through to the default stylesheet.
    }
  }
  const doc = document.implementation.createDocument(SPREADSHEET_NS, "styleSheet");
  ensureBaseCollections(doc.documentElement);
  return doc;
}

function ensureBaseCollections(styleSheet: Element): void {
  const doc = styleSheet.ownerDocument;
  const fonts = ensureChild(styleSheet, "fonts");
  if (children(fonts, "font").length === 0) {
    const font = doc.createElementNS(SPREADSHEET_NS, "font");
    const size = doc.createElementNS(SPREADSHEET_NS, "sz");
    size.setAttribute("val", "11");
    const name = doc.createElementNS(SPREADSHEET_NS, "name");
    name.setAttribute("val", "Aptos");
    font.append(size, name);
    fonts.appendChild(font);
  }
  fonts.setAttribute("count", String(children(fonts, "font").length));

  const fills = ensureChild(styleSheet, "fills");
  if (children(fills, "fill").length === 0) {
    const fill = doc.createElementNS(SPREADSHEET_NS, "fill");
    const patternFill = doc.createElementNS(SPREADSHEET_NS, "patternFill");
    patternFill.setAttribute("patternType", "none");
    fill.appendChild(patternFill);
    fills.appendChild(fill);
  }
  fills.setAttribute("count", String(children(fills, "fill").length));

  const borders = ensureChild(styleSheet, "borders");
  if (children(borders, "border").length === 0) {
    borders.appendChild(doc.createElementNS(SPREADSHEET_NS, "border"));
  }
  borders.setAttribute("count", String(children(borders, "border").length));

  const cellStyleXfs = ensureChild(styleSheet, "cellStyleXfs");
  if (children(cellStyleXfs, "xf").length === 0) {
    cellStyleXfs.appendChild(createDefaultXf(doc));
  }
  cellStyleXfs.setAttribute("count", String(children(cellStyleXfs, "xf").length));

  const cellXfs = ensureChild(styleSheet, "cellXfs");
  if (children(cellXfs, "xf").length === 0) {
    cellXfs.appendChild(createDefaultXf(doc));
  }
  cellXfs.setAttribute("count", String(children(cellXfs, "xf").length));

  const cellStyles = ensureChild(styleSheet, "cellStyles");
  if (children(cellStyles, "cellStyle").length === 0) {
    const cellStyle = doc.createElementNS(SPREADSHEET_NS, "cellStyle");
    cellStyle.setAttribute("name", "Normal");
    cellStyle.setAttribute("xfId", "0");
    cellStyle.setAttribute("builtinId", "0");
    cellStyles.appendChild(cellStyle);
  }
  cellStyles.setAttribute("count", String(children(cellStyles, "cellStyle").length));

  const dxfs = ensureChild(styleSheet, "dxfs");
  dxfs.setAttribute("count", String(children(dxfs, "dxf").length));
}

function createDifferentialFormatElement(doc: Document, definition: DifferentialFormatDefinition): Element {
  const dxf = doc.createElementNS(SPREADSHEET_NS, "dxf");
  const textColor = cssColorToArgb(definition.textColor);
  if (textColor) {
    const font = doc.createElementNS(SPREADSHEET_NS, "font");
    const color = doc.createElementNS(SPREADSHEET_NS, "color");
    color.setAttribute("rgb", textColor);
    font.appendChild(color);
    dxf.appendChild(font);
  }

  const fillColor = cssColorToArgb(definition.fillColor);
  if (fillColor) {
    const fill = doc.createElementNS(SPREADSHEET_NS, "fill");
    const patternFill = doc.createElementNS(SPREADSHEET_NS, "patternFill");
    patternFill.setAttribute("patternType", "solid");
    const fgColor = doc.createElementNS(SPREADSHEET_NS, "fgColor");
    fgColor.setAttribute("rgb", fillColor);
    patternFill.appendChild(fgColor);
    fill.appendChild(patternFill);
    dxf.appendChild(fill);
  }
  return dxf;
}

function createDefaultXf(doc: Document): Element {
  const xf = doc.createElementNS(SPREADSHEET_NS, "xf");
  normalizeXf(xf);
  return xf;
}

function normalizeXf(xf: Element): void {
  if (!xf.getAttribute("numFmtId")) {
    xf.setAttribute("numFmtId", "0");
  }
  if (!xf.getAttribute("fontId")) {
    xf.setAttribute("fontId", "0");
  }
  if (!xf.getAttribute("fillId")) {
    xf.setAttribute("fillId", "0");
  }
  if (!xf.getAttribute("borderId")) {
    xf.setAttribute("borderId", "0");
  }
  if (!xf.getAttribute("xfId")) {
    xf.setAttribute("xfId", "0");
  }
}

function applyAlignment(xf: Element, definition: CellAlignmentDefinition): void {
  const alignment = ensureChild(xf, "alignment");
  if (definition.horizontal) {
    alignment.setAttribute("horizontal", definition.horizontal);
  }
  if (definition.vertical) {
    alignment.setAttribute("vertical", definition.vertical === "middle" ? "center" : definition.vertical);
  }
  if (definition.wrapText !== undefined) {
    if (definition.wrapText) {
      alignment.setAttribute("wrapText", "1");
    } else {
      alignment.removeAttribute("wrapText");
    }
  }
  if (alignment.attributes.length === 0) {
    alignment.remove();
    xf.removeAttribute("applyAlignment");
    return;
  }
  xf.setAttribute("applyAlignment", "1");
}

function ensureChild(parent: Element, localName: string): Element {
  const existing = children(parent, localName)[0];
  if (existing) {
    return existing;
  }
  const child = parent.ownerDocument.createElementNS(SPREADSHEET_NS, localName);
  parent.appendChild(child);
  return child;
}

function children(parent: Element | null | undefined, localName: string): Element[] {
  return parent ? [...parent.children].filter((child): child is Element => child.localName === localName) : [];
}

function findEquivalentXf(xfs: Element[], expected: Element): number {
  const expectedKey = elementKey(expected);
  return xfs.findIndex((xf) => elementKey(xf) === expectedKey);
}

function attributesKey(element: Element): string {
  return [...element.attributes]
    .map((attribute) => [attribute.name, attribute.value] as const)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([name, value]) => `${name}=${value}`)
    .join("|");
}

function elementKey(element: Element): string {
  const childrenKey = [...element.children].map(elementKey).join("");
  return `${element.localName}[${attributesKey(element)}]${childrenKey}`;
}

function cssColorToArgb(color?: string): string | undefined {
  const match = /^#?([\da-f]{6})$/i.exec(color ?? "");
  return match ? `FF${match[1].toUpperCase()}` : undefined;
}
