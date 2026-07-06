import type { CellAddress } from "../model/types";
import type { MacroDiagnostic, MacroManifest } from "./types";

type WorkerRequest =
  | { type: "execute"; id: string; code: string; manifest: MacroManifest }
  | { type: "api-result"; callId: string; ok: boolean; value?: unknown; error?: string };

type ApiCall = {
  resolve(value: unknown): void;
  reject(error: Error): void;
};

const pendingApiCalls = new Map<string, ApiCall>();
let apiCallCount = 0;
let maxApiCalls = 0;

self.addEventListener("message", (event: MessageEvent<WorkerRequest>) => {
  const message = event.data;
  if (message.type === "api-result") {
    const pending = pendingApiCalls.get(message.callId);
    pendingApiCalls.delete(message.callId);
    if (!pending) {
      return;
    }
    if (message.ok) {
      pending.resolve(message.value);
    } else {
      pending.reject(new Error(message.error ?? "Macro API call failed"));
    }
    return;
  }

  if (message.type === "execute") {
    execute(message.id, message.code, message.manifest).catch((error: unknown) => {
      postDiagnostics(message.id, false, [
        {
          level: "error",
          message: error instanceof Error ? error.message : "Macro failed",
          stack: error instanceof Error ? error.stack : undefined,
        },
      ]);
    });
  }
});

async function execute(id: string, code: string, manifest: MacroManifest): Promise<void> {
  maxApiCalls = manifest.maxApiCalls;
  apiCallCount = 0;
  rejectForbiddenGlobals(code);
  const blob = new Blob([code], { type: "text/javascript" });
  const url = URL.createObjectURL(blob);
  try {
    const module = await import(/* @vite-ignore */ url);
    const entry = manifest.entry ? module[manifest.entry] : module.default ?? module.run;
    if (typeof entry !== "function") {
      throw new Error("Macro module must export default, run, or the manifest entry function.");
    }
    await entry(createApi(id, manifest));
    postDiagnostics(id, true, [{ level: "info", message: "Macro completed" }]);
  } finally {
    URL.revokeObjectURL(url);
  }
}

function createApi(id: string, manifest: MacroManifest) {
  return Object.freeze({
    getCell(address: CellAddress) {
      requirePermission(manifest, "workbook.read");
      return callHost(id, "getCell", address);
    },
    setCell(address: CellAddress, value: string) {
      requirePermission(manifest, "workbook.write");
      return callHost(id, "setCell", { address, value });
    },
    log(message: string) {
      return callHost(id, "log", String(message));
    },
    notify(message: string) {
      requirePermission(manifest, "ui.notify");
      return callHost(id, "notify", String(message));
    },
  });
}

function callHost(id: string, method: string, payload: unknown): Promise<unknown> {
  apiCallCount += 1;
  if (apiCallCount > maxApiCalls) {
    return Promise.reject(new Error("Macro API call limit exceeded"));
  }
  const callId = crypto.randomUUID();
  self.postMessage({ type: "api-call", id, callId, method, payload });
  return new Promise((resolve, reject) => {
    pendingApiCalls.set(callId, { resolve, reject });
  });
}

function requirePermission(manifest: MacroManifest, permission: string): void {
  if (!manifest.permissions.includes(permission as never)) {
    throw new Error(`Macro permission denied: ${permission}`);
  }
}

function rejectForbiddenGlobals(code: string): void {
  const forbidden = /\b(?:window|document|localStorage|indexedDB|fetch|XMLHttpRequest|FileSystemHandle|queryLocalFonts)\b/;
  if (forbidden.test(code)) {
    throw new Error("Macro references forbidden browser or file/font globals.");
  }
}

function postDiagnostics(id: string, ok: boolean, diagnostics: MacroDiagnostic[]): void {
  self.postMessage({ type: "complete", id, ok, diagnostics });
}
