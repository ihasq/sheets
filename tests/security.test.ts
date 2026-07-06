import { describe, expect, it } from "vitest";
import { sanitizePastedHtml } from "../src/security/sanitizeHtml";

describe("paste sanitization", () => {
  it("removes scripts, event handlers, and dangerous URLs", () => {
    const sanitized = sanitizePastedHtml('<div onclick="alert(1)"><script>bad()</script><a href="javascript:bad()">x</a></div>');
    expect(sanitized).not.toContain("script");
    expect(sanitized).not.toContain("onclick");
    expect(sanitized).not.toContain("javascript:");
  });
});
