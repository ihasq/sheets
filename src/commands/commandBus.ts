import { exportCsv, openWorkbook, saveWorkbook, saveWorkbookAs } from "../file/fileSystem";
import { queryLocalFontMetadata, type LocalFontState } from "../fonts/localFonts";
import { workbookStore } from "../store/workbookStore";

export type CommandId =
  | "file.open"
  | "file.save"
  | "file.saveAs"
  | "file.exportCsv"
  | "file.exportTsv"
  | "edit.undo"
  | "edit.redo"
  | "calc.recalculate"
  | "view.zoomIn"
  | "view.zoomOut"
  | "font.queryLocal"
  | "macro.runSample";

export type CommandContext = {
  onFonts?: (state: LocalFontState) => void;
  onMacro?: () => Promise<void>;
};

type CommandHandler = (ctx?: CommandContext) => Promise<void> | void;

const handlers = new Map<CommandId, CommandHandler>([
  ["file.open", () => openWorkbook()],
  ["file.save", () => saveWorkbook()],
  ["file.saveAs", () => saveWorkbookAs()],
  ["file.exportCsv", () => exportCsv(workbookStore, ",")],
  ["file.exportTsv", () => exportCsv(workbookStore, "\t")],
  ["edit.undo", () => workbookStore.undo()],
  ["edit.redo", () => workbookStore.redo()],
  ["calc.recalculate", () => workbookStore.recalculateAll()],
  [
    "view.zoomIn",
    () => {
      const snapshot = workbookStore.getSnapshot();
      workbookStore.setViewport({ zoom: snapshot.viewport.zoom + 0.1 });
    },
  ],
  [
    "view.zoomOut",
    () => {
      const snapshot = workbookStore.getSnapshot();
      workbookStore.setViewport({ zoom: snapshot.viewport.zoom - 0.1 });
    },
  ],
  [
    "font.queryLocal",
    async (ctx) => {
      const state = await queryLocalFontMetadata();
      ctx?.onFonts?.(state);
      workbookStore.setStatus(state.message);
    },
  ],
  ["macro.runSample", (ctx) => ctx?.onMacro?.()],
]);

export async function dispatchCommand(command: CommandId, ctx?: CommandContext): Promise<void> {
  const handler = handlers.get(command);
  if (!handler) {
    throw new Error(`Unknown command: ${command}`);
  }
  try {
    await handler(ctx);
  } catch (error) {
    if (isAbortError(error)) {
      workbookStore.setStatus("File operation cancelled");
      return;
    }
    workbookStore.setStatus(error instanceof Error ? error.message : "Command failed");
    console.error(error);
  }
}

function isAbortError(error: unknown): boolean {
  return error instanceof DOMException ? error.name === "AbortError" : error instanceof Error && error.name === "AbortError";
}
