import { describe, expect, it } from "vitest";
import { appendAlignmentStyle, appendDifferentialFormat, appendNumberFormatStyle } from "../src/model/styleEditing";
import { createCellStyleResolver, createDifferentialStyleResolver, formatCellDisplay, parseStylesheet } from "../src/model/styleResolver";

const stylesheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Aptos"/></font>
    <font><b/><i/><u/><color rgb="FF156082"/><sz val="11"/><name val="Aptos"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border/>
    <border>
      <left style="medium"><color rgb="FF156082"/></left>
      <right style="medium"><color rgb="FF156082"/></right>
      <top style="medium"><color rgb="FF156082"/></top>
      <bottom style="medium"><color rgb="FF156082"/></bottom>
    </border>
  </borders>
  <numFmts count="1">
    <numFmt numFmtId="165" formatCode="$#,##0.00"/>
  </numFmts>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>`;

describe("styleResolver", () => {
  it("parses font and fill styles from SpreadsheetML cellXfs", () => {
    expect(parseStylesheet(stylesheetXml)).toEqual([
      {},
      {
        fontStyle: "italic",
        fontWeight: "bold",
        textColor: "#156082",
        textDecoration: "underline",
      },
      {
        fillColor: "#FFF2CC",
        fontStyle: "italic",
        fontWeight: "bold",
        textColor: "#156082",
        textDecoration: "underline",
      },
      {
        numberFormat: "0.00%",
      },
      {
        numberFormat: "m/d/yy",
      },
      {
        numberFormat: "$#,##0.00",
      },
      {
        border: {
          bottom: { color: "#156082", style: "medium", width: 2 },
          left: { color: "#156082", style: "medium", width: 2 },
          right: { color: "#156082", style: "medium", width: 2 },
          top: { color: "#156082", style: "medium", width: 2 },
        },
      },
      {
        horizontalAlign: "center",
        verticalAlign: "middle",
        wrapText: true,
      },
    ]);
  });

  it("returns undefined for default or invalid style ids", () => {
    const resolve = createCellStyleResolver(stylesheetXml);

    expect(resolve()).toBeUndefined();
    expect(resolve("missing")).toBeUndefined();
    expect(resolve("99")).toBeUndefined();
    expect(resolve("2")).toEqual({
      fillColor: "#FFF2CC",
      fontStyle: "italic",
      fontWeight: "bold",
      textColor: "#156082",
      textDecoration: "underline",
    });
  });

  it("formats numeric display values with resolved number formats", () => {
    const resolve = createCellStyleResolver(stylesheetXml);

    expect(formatCellDisplay(0.125, resolve("3"))).toBe("12.50%");
    expect(formatCellDisplay(44927, resolve("4"))).toBe("1/1/23");
    expect(formatCellDisplay(1234.5, resolve("5"))).toBe("$1,234.50");
    expect(formatCellDisplay("1234.5", resolve("5"))).toBe("1234.5");
  });

  it("appends number-format styles while preserving base cell formatting", () => {
    const result = appendNumberFormatStyle(stylesheetXml, "2", "percent");
    const appendedStyle = createCellStyleResolver(result.sourceXml)(result.styleId);

    expect(result.styleId).toBe("8");
    expect(appendedStyle).toEqual({
      fillColor: "#FFF2CC",
      fontStyle: "italic",
      fontWeight: "bold",
      numberFormat: "0.00%",
      textColor: "#156082",
      textDecoration: "underline",
    });
  });

  it("appends alignment styles and resolves SVG alignment hints", () => {
    const result = appendAlignmentStyle(undefined, undefined, { horizontal: "center", vertical: "middle", wrapText: true });
    const resolve = createCellStyleResolver(result.sourceXml);

    expect(result.styleId).toBe("1");
    expect(resolve(result.styleId)).toEqual({
      horizontalAlign: "center",
      verticalAlign: "middle",
      wrapText: true,
    });
  });

  it("creates a default stylesheet when applying a format to an unstyled workbook", () => {
    const result = appendNumberFormatStyle(undefined, undefined, "currency");
    const resolve = createCellStyleResolver(result.sourceXml);

    expect(result.styleId).toBe("1");
    expect(resolve(result.styleId)?.numberFormat).toBe('_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)');
    expect(formatCellDisplay(1234.5, resolve(result.styleId))).toBe("$1,234.50");
  });

  it("appends and resolves differential formats for conditional formatting", () => {
    const result = appendDifferentialFormat(undefined, { fillColor: "#FFF2CC", textColor: "#7A4D00" });
    const resolve = createDifferentialStyleResolver(result.sourceXml);

    expect(result.dxfId).toBe("0");
    expect(resolve(result.dxfId)).toEqual({
      fillColor: "#FFF2CC",
      textColor: "#7A4D00",
    });
  });
});
