import { sanitizePastedHtml } from "../security/sanitizeHtml";

export type ClipboardMatrix = string[][];

export type ClipboardPayload = {
  text?: string;
  html?: string;
};

export function parseClipboardPayload(payload: ClipboardPayload): ClipboardMatrix {
  if (payload.html) {
    const matrix = parseHtmlTable(payload.html);
    if (matrix.length > 0) {
      return matrix;
    }
  }
  return parseDelimitedText(payload.text ?? "");
}

export function matrixToTsv(matrix: ClipboardMatrix): string {
  return matrix.map((row) => row.map(escapeTsvCell).join("\t")).join("\n");
}

export function matrixToHtml(matrix: ClipboardMatrix): string {
  const rows = matrix
    .map((row) => `<tr>${row.map((cell) => `<td>${escapeHtml(cell)}</td>`).join("")}</tr>`)
    .join("");
  return `<table>${rows}</table>`;
}

function parseHtmlTable(html: string): ClipboardMatrix {
  const sanitized = sanitizePastedHtml(html);
  const doc = new DOMParser().parseFromString(sanitized, "text/html");
  const table = doc.querySelector("table");
  if (!table) {
    return [];
  }
  const matrix: ClipboardMatrix = [];
  for (const row of [...table.querySelectorAll("tr")]) {
    const values = [...row.querySelectorAll("th,td")].map((cell) => normalizeCellText(cell.textContent ?? ""));
    if (values.length > 0) {
      matrix.push(values);
    }
  }
  return matrix;
}

function parseDelimitedText(text: string): ClipboardMatrix {
  const normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n$/, "");
  if (normalized === "") {
    return [[""]];
  }
  const delimiter = normalized.includes("\t") ? "\t" : ",";
  return normalized.split("\n").map((line) => parseDelimitedLine(line, delimiter));
}

function parseDelimitedLine(line: string, delimiter: "," | "\t"): string[] {
  const result: string[] = [];
  let value = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];
    if (char === '"' && inQuotes && line[i + 1] === '"') {
      value += '"';
      i += 1;
      continue;
    }
    if (char === '"') {
      inQuotes = !inQuotes;
      continue;
    }
    if (char === delimiter && !inQuotes) {
      result.push(value);
      value = "";
      continue;
    }
    value += char;
  }
  result.push(value);
  return result;
}

function normalizeCellText(value: string): string {
  return value.replace(/\u00a0/g, " ").trim();
}

function escapeTsvCell(value: string): string {
  if (value.includes("\t") || value.includes("\n") || value.includes('"')) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
