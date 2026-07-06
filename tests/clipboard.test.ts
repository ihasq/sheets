import { describe, expect, it } from "vitest";
import { matrixToHtml, matrixToTsv, parseClipboardPayload } from "../src/clipboard/clipboard";

describe("clipboard conversion", () => {
  it("parses TSV clipboard text", () => {
    expect(parseClipboardPayload({ text: "A\tB\nC\tD\n" })).toEqual([
      ["A", "B"],
      ["C", "D"],
    ]);
  });

  it("parses sanitized HTML tables", () => {
    const matrix = parseClipboardPayload({
      html: '<table><tr><td onclick="bad()">A</td><td><script>bad()</script>B</td></tr></table>',
      text: "fallback",
    });
    expect(matrix).toEqual([["A", "B"]]);
  });

  it("serializes selected cells as TSV and HTML", () => {
    const matrix = [
      ["=SUM(A1:A2)", "Text"],
      ["3", "4"],
    ];
    expect(matrixToTsv(matrix)).toBe("=SUM(A1:A2)\tText\n3\t4");
    expect(matrixToHtml(matrix)).toContain("<td>=SUM(A1:A2)</td>");
  });
});
