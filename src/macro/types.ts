import type { CellAddress } from "../model/types";

export type MacroPermission =
  | "workbook.read"
  | "workbook.write"
  | "ui.notify"
  | "file.save"
  | "external.link"
  | "font.rawBytes";

export type MacroManifest = {
  id: string;
  name: string;
  language: "javascript" | "typescript";
  permissions: MacroPermission[];
  entry?: string;
  timeoutMs: number;
  maxApiCalls: number;
};

export type MacroDiagnostic = {
  level: "info" | "warning" | "error";
  message: string;
  stack?: string;
};

export type MacroRunResult = {
  ok: boolean;
  diagnostics: MacroDiagnostic[];
};

export type MacroWorkbookApi = {
  getCell(address: CellAddress): Promise<unknown>;
  setCell(address: CellAddress, value: string): Promise<void>;
  log(message: string): Promise<void>;
  notify(message: string): Promise<void>;
};
