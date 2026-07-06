import { useSyncExternalStore } from "react";
import { workbookStore, type WorkbookSnapshot } from "./workbookStore";

export function useWorkbookSnapshot(): WorkbookSnapshot {
  return useSyncExternalStore(workbookStore.subscribe, workbookStore.getSnapshot, workbookStore.getSnapshot);
}
