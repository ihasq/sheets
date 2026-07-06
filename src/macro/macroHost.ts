import { scalarToDisplay } from "../model/types";
import { workbookStore } from "../store/workbookStore";
import { transpileTypeScriptMacro } from "./oxc-wasm";
import type { MacroDiagnostic, MacroManifest, MacroRunResult } from "./types";

type HostMessage =
  | { type: "api-call"; id: string; callId: string; method: string; payload: unknown }
  | { type: "complete"; id: string; ok: boolean; diagnostics: MacroDiagnostic[] };

export async function runMacro(source: string, manifest: MacroManifest): Promise<MacroRunResult> {
  validateManifest(manifest);
  const diagnostics: MacroDiagnostic[] = [];
  const code =
    manifest.language === "typescript"
      ? await transpileTypeScriptMacro(source).then((result) => {
          diagnostics.push(...result.diagnostics.map((message) => ({ level: "warning" as const, message })));
          return result.code;
        })
      : source;

  return new Promise((resolve) => {
    workbookStore.beginHistoryBatch(`Macro: ${manifest.name}`, "macro");
    const worker = new Worker(new URL("./macro.worker.ts", import.meta.url), { type: "module" });
    const timeout = window.setTimeout(() => {
      worker.terminate();
      workbookStore.endHistoryBatch(true);
      resolve({
        ok: false,
        diagnostics: [...diagnostics, { level: "error", message: "Macro timed out and the worker was terminated." }],
      });
    }, manifest.timeoutMs);

    worker.addEventListener("message", async (event: MessageEvent<HostMessage>) => {
      const message = event.data;
      if (message.type === "api-call") {
        handleApiCall(worker, message, diagnostics);
        return;
      }
      if (message.type === "complete") {
        window.clearTimeout(timeout);
        worker.terminate();
        workbookStore.endHistoryBatch(true);
        resolve({
          ok: message.ok,
          diagnostics: [...diagnostics, ...message.diagnostics],
        });
      }
    });

    worker.postMessage({ type: "execute", id: manifest.id, code, manifest });
  });
}

function validateManifest(manifest: MacroManifest): void {
  if (!manifest.id || !manifest.name) {
    throw new Error("Macro manifest requires id and name.");
  }
  if (manifest.timeoutMs < 100 || manifest.timeoutMs > 30_000) {
    throw new Error("Macro timeout must be between 100ms and 30000ms.");
  }
  if (manifest.maxApiCalls < 1 || manifest.maxApiCalls > 10_000) {
    throw new Error("Macro API call limit must be between 1 and 10000.");
  }
}

function handleApiCall(worker: Worker, message: Extract<HostMessage, { type: "api-call" }>, diagnostics: MacroDiagnostic[]): void {
  try {
    switch (message.method) {
      case "getCell": {
        const address = message.payload as Parameters<typeof workbookStore.getCellValue>[0];
        worker.postMessage({ type: "api-result", callId: message.callId, ok: true, value: scalarToDisplay(workbookStore.getCellValue(address)) });
        return;
      }
      case "setCell": {
        const payload = message.payload as { address: Parameters<typeof workbookStore.setCellRaw>[0]; value: string };
        workbookStore.setCellRaw(payload.address, payload.value, "macro");
        worker.postMessage({ type: "api-result", callId: message.callId, ok: true });
        return;
      }
      case "log": {
        diagnostics.push({ level: "info", message: String(message.payload) });
        worker.postMessage({ type: "api-result", callId: message.callId, ok: true });
        return;
      }
      case "notify": {
        workbookStore.setStatus(String(message.payload));
        worker.postMessage({ type: "api-result", callId: message.callId, ok: true });
        return;
      }
      default:
        throw new Error(`Unknown macro API method: ${message.method}`);
    }
  } catch (error) {
    worker.postMessage({
      type: "api-result",
      callId: message.callId,
      ok: false,
      error: error instanceof Error ? error.message : "Macro API call failed",
    });
  }
}
