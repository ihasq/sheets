import { afterEach, describe, expect, it, vi } from "vitest";
import { dispatchCommand } from "../src/commands/commandBus";
import { workbookStore } from "../src/store/workbookStore";

const originalOpenPicker = window.showOpenFilePicker;

describe("command bus", () => {
  afterEach(() => {
    Object.defineProperty(window, "showOpenFilePicker", {
      configurable: true,
      writable: true,
      value: originalOpenPicker,
    });
    vi.restoreAllMocks();
  });

  it("handles user-cancelled file pickers without rejecting", async () => {
    Object.defineProperty(window, "showOpenFilePicker", {
      configurable: true,
      writable: true,
      value: vi.fn().mockRejectedValue(new DOMException("The user aborted a request.", "AbortError")),
    });

    await expect(dispatchCommand("file.open")).resolves.toBeUndefined();

    expect(workbookStore.getSnapshot().statusText).toBe("File operation cancelled");
  });
});
