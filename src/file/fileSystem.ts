import type { FilePickerOptions, FileSystemFileHandle } from "../types/browser";
import { workbookFromXlsx, workbookToXlsx } from "./openXml";
import { workbookStore, type WorkbookStore } from "../store/workbookStore";
import { createWorkbook } from "../model/workbook";

const workbookTypes: FilePickerOptions["types"] = [
  {
    description: "Spreadsheet files",
    accept: {
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
      "application/vnd.ms-excel.sheet.macroEnabled.12": [".xlsm"],
      "text/csv": [".csv"],
      "text/tab-separated-values": [".tsv"],
      "application/json": [".json"],
    },
  },
];

export async function openWorkbook(store: WorkbookStore = workbookStore): Promise<void> {
  if (window.showOpenFilePicker) {
    const [handle] = await window.showOpenFilePicker({
      types: workbookTypes,
      excludeAcceptAllOption: false,
      multiple: false,
    });
    if (!handle) {
      return;
    }
    const file = await handle.getFile();
    await loadFileWithDiagnostic(file, store, handle);
    return;
  }
  const file = await chooseFileFallback();
  if (file) {
    await loadFileWithDiagnostic(file, store);
    store.setStatus("Opened via fallback file input; maximum compatibility mode is unavailable.");
  }
}

export async function saveWorkbook(store: WorkbookStore = workbookStore): Promise<void> {
  const existing = store.getFileHandle<FileSystemFileHandle>();
  if (existing) {
    if (await ensurePermission(existing, "readwrite")) {
      const blob = await serializeForHandle(existing.name, store);
      const writable = await existing.createWritable();
      await writable.write(blob);
      await writable.close();
      store.setStatus(`Saved ${existing.name}`);
      return;
    }
    await saveWorkbookAs(store, `Write permission denied for ${existing.name}; saved a copy instead.`);
    return;
  }
  await saveWorkbookAs(store);
}

export async function saveWorkbookAs(store: WorkbookStore = workbookStore, statusSuffix?: string): Promise<void> {
  const suggestedName = `${store.getWorkbook().metadata.name || "Book1"}.xlsx`;
  const blob = await workbookToXlsx(store.getWorkbook());
  if (window.showSaveFilePicker) {
    const handle = await window.showSaveFilePicker({
      suggestedName,
      types: workbookTypes,
      excludeAcceptAllOption: false,
    });
    const writable = await handle.createWritable();
    await writable.write(blob);
    await writable.close();
    store.setFileHandle(handle, handle.name);
    store.setStatus(statusSuffix ? `Saved ${handle.name}. ${statusSuffix}` : `Saved ${handle.name}`);
    return;
  }
  downloadBlob(blob, suggestedName);
  store.setStatus(
    statusSuffix
      ? `${statusSuffix} Downloaded via Blob fallback; maximum compatibility mode is unavailable.`
      : "Downloaded via Blob fallback; maximum compatibility mode is unavailable.",
  );
}

export async function exportCsv(store: WorkbookStore = workbookStore, delimiter: "," | "\t" = ","): Promise<void> {
  const extension = delimiter === "\t" ? "tsv" : "csv";
  const type = delimiter === "\t" ? "text/tab-separated-values" : "text/csv";
  const blob = new Blob([store.exportCsv(delimiter)], { type });
  downloadBlob(blob, `${store.getWorkbook().metadata.name}.${extension}`);
  store.setStatus(`Exported ${extension.toUpperCase()}`);
}

async function loadFile(file: File, store: WorkbookStore, handle?: FileSystemFileHandle): Promise<void> {
  const lower = file.name.toLowerCase();
  if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) {
    const workbook = await workbookFromXlsx(await file.arrayBuffer(), file.name);
    store.replaceWorkbook(workbook, handle);
    return;
  }
  if (lower.endsWith(".csv") || lower.endsWith(".tsv")) {
    const workbook = createWorkbook(file.name.replace(/\.(csv|tsv)$/i, ""));
    store.replaceWorkbook(workbook, handle);
    store.importDelimited(await file.text(), lower.endsWith(".tsv") ? "\t" : ",");
    return;
  }
  if (lower.endsWith(".json")) {
    const parsed = JSON.parse(await file.text());
    if (!parsed || typeof parsed !== "object") {
      throw new Error("Invalid workbook JSON");
    }
    store.replaceWorkbook(parsed, handle);
    return;
  }
  throw new Error(`Unsupported file type: ${file.name}`);
}

async function loadFileWithDiagnostic(file: File, store: WorkbookStore, handle?: FileSystemFileHandle): Promise<void> {
  try {
    await loadFile(file, store, handle);
  } catch (error) {
    throw new Error(`Failed to open ${file.name}: ${errorMessage(error)}`);
  }
}

function errorMessage(error: unknown): string {
  return error instanceof Error && error.message ? error.message : "The file could not be read.";
}

async function serializeForHandle(name: string, store: WorkbookStore): Promise<Blob> {
  const lower = name.toLowerCase();
  if (lower.endsWith(".csv")) {
    return new Blob([store.exportCsv(",")], { type: "text/csv" });
  }
  if (lower.endsWith(".tsv")) {
    return new Blob([store.exportCsv("\t")], { type: "text/tab-separated-values" });
  }
  if (lower.endsWith(".json")) {
    return new Blob([JSON.stringify(store.getWorkbook(), null, 2)], { type: "application/json" });
  }
  return workbookToXlsx(store.getWorkbook());
}

async function ensurePermission(handle: FileSystemFileHandle, mode: "read" | "readwrite"): Promise<boolean> {
  if (!handle.queryPermission || !handle.requestPermission) {
    return true;
  }
  if ((await handle.queryPermission({ mode })) === "granted") {
    return true;
  }
  return (await handle.requestPermission({ mode })) === "granted";
}

function chooseFileFallback(): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".xlsx,.xlsm,.csv,.tsv,.json";
    input.addEventListener("change", () => resolve(input.files?.[0] ?? null), { once: true });
    input.click();
  });
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  anchor.click();
  URL.revokeObjectURL(url);
}
