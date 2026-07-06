import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS, type CellAddress, type CellRange } from "./types";

export function cellKey(address: CellAddress): string {
  return `${address.sheetId}!${address.row}:${address.col}`;
}

export function localCellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function columnNameToNumber(name: string): number {
  let col = 0;
  for (const char of name.toUpperCase()) {
    const code = char.charCodeAt(0);
    if (code < 65 || code > 90) {
      throw new Error(`Invalid column name: ${name}`);
    }
    col = col * 26 + (code - 64);
  }
  return col;
}

export function columnNumberToName(col: number): string {
  if (!Number.isInteger(col) || col < 1) {
    throw new Error(`Invalid column number: ${col}`);
  }

  let value = col;
  let name = "";
  while (value > 0) {
    const rem = (value - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}

export function parseA1Reference(ref: string, sheetId: string): CellAddress {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/.exec(ref.trim());
  if (!match) {
    throw new Error(`Invalid A1 reference: ${ref}`);
  }
  return {
    sheetId,
    row: Number(match[2]),
    col: columnNameToNumber(match[1]),
  };
}

export function parseR1C1Reference(ref: string, base: Pick<CellAddress, "row" | "col">, sheetId: string): CellAddress {
  const match = /^R(\[(-?\d+)\]|([1-9][0-9]*)?)C(\[(-?\d+)\]|([1-9][0-9]*)?)$/i.exec(ref.trim());
  if (!match) {
    throw new Error(`Invalid R1C1 reference: ${ref}`);
  }

  const row = resolveR1C1Axis(base.row, match[2], match[3]);
  const col = resolveR1C1Axis(base.col, match[5], match[6]);
  if (row < 1 || row > EXCEL_MAX_ROWS || col < 1 || col > EXCEL_MAX_COLS) {
    throw new Error(`R1C1 reference out of bounds: ${ref}`);
  }
  return { sheetId, row, col };
}

export function toA1(address: Pick<CellAddress, "row" | "col">): string {
  return `${columnNumberToName(address.col)}${address.row}`;
}

export function normalizeRange(start: CellAddress, end: CellAddress): CellRange {
  if (start.sheetId !== end.sheetId) {
    throw new Error("3D ranges are not supported in the initial formula engine");
  }
  return {
    sheetId: start.sheetId,
    startRow: Math.min(start.row, end.row),
    startCol: Math.min(start.col, end.col),
    endRow: Math.max(start.row, end.row),
    endCol: Math.max(start.col, end.col),
  };
}

export function* iterateRange(range: CellRange, maxCells = 10_000): Iterable<CellAddress> {
  let count = 0;
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let col = range.startCol; col <= range.endCol; col += 1) {
      count += 1;
      if (count > maxCells) {
        return;
      }
      yield { sheetId: range.sheetId, row, col };
    }
  }
}

export function rangeSize(range: CellRange): number {
  return (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1);
}

function resolveR1C1Axis(base: number, relativeOffset: string | undefined, absoluteIndex: string | undefined): number {
  if (relativeOffset !== undefined) {
    return base + Number(relativeOffset);
  }
  if (absoluteIndex !== undefined && absoluteIndex !== "") {
    return Number(absoluteIndex);
  }
  return base;
}
