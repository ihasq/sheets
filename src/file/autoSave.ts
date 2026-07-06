import type { WorkbookModel } from "../model/types";
import { workbookStore, type WorkbookStore } from "../store/workbookStore";

const DB_NAME = "sheets-autosave";
const DB_VERSION = 1;
const STORE_NAME = "drafts";
const LATEST_DRAFT_ID = "latest";
const DEFAULT_DEBOUNCE_MS = 250;

export type AutosaveDraft = {
  id: typeof LATEST_DRAFT_ID;
  savedAt: number;
  workbookName: string;
  activeSheetId: string;
  fileHandleName?: string;
  workbook: WorkbookModel;
};

export function connectWorkbookAutosave(store: WorkbookStore = workbookStore, debounceMs = DEFAULT_DEBOUNCE_MS): () => void {
  if (!("indexedDB" in window)) {
    return () => undefined;
  }

  let timeoutId: number | undefined;
  const unsubscribe = store.subscribe(() => {
    window.clearTimeout(timeoutId);
    timeoutId = window.setTimeout(() => {
      void saveDraft(store.getWorkbook());
    }, debounceMs);
  });

  return () => {
    window.clearTimeout(timeoutId);
    unsubscribe();
  };
}

export async function saveDraft(workbook: WorkbookModel): Promise<void> {
  const db = await openAutosaveDb();
  try {
    const tx = db.transaction(STORE_NAME, "readwrite");
    const draft: AutosaveDraft = {
      id: LATEST_DRAFT_ID,
      savedAt: Date.now(),
      workbookName: workbook.metadata.name,
      activeSheetId: workbook.activeSheetId,
      fileHandleName: workbook.fileHandleName,
      workbook,
    };
    await requestToPromise(tx.objectStore(STORE_NAME).put(draft));
    await transactionDone(tx);
  } finally {
    db.close();
  }
}

function openAutosaveDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: "id" });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error("Failed to open autosave storage."));
  });
}

function requestToPromise<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed."));
  });
}

function transactionDone(tx: IDBTransaction): Promise<void> {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onabort = () => reject(tx.error ?? new Error("IndexedDB transaction aborted."));
    tx.onerror = () => reject(tx.error ?? new Error("IndexedDB transaction failed."));
  });
}
