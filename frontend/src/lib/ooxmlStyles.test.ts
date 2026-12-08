import JSZip from "jszip";
import { describe, it, expect } from "vitest";
import { applyStylesFromOoxml, styleFromXf } from "./ooxmlStyles";
import type { WorkbookModel } from "./workbookModel";

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="0.00%"/></numFmts>
  <fonts count="2">
    <font><sz val="11"/><color theme="1"/><name val="宋体"/><charset val="134"/><scheme val="minor"/></font>
    <font><b/><sz val="14"/><color rgb="FFFF0000"/><name val="微软雅黑"/><charset val="134"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>
  </borders>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>`;

const WORKBOOK_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`;

const RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`;

const SHEET_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1">
  <c r="A1" s="1" t="s"><v>0</v></c>
  <c r="B1" s="2" t="s"><v>1</v></c>
  <c r="C1" s="4" t="s"><v>2</v></c>
  <c r="D1" s="3" t="n"><v>0.5</v></c>
  <c r="E1" s="0"><v>9</v></c>
</row>
</sheetData>
</worksheet>`;

async function buildZip(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file("xl/styles.xml", STYLES_XML);
  zip.file("xl/workbook.xml", WORKBOOK_XML);
  zip.file("xl/_rels/workbook.xml.rels", RELS_XML);
  zip.file("xl/worksheets/sheet1.xml", SHEET_XML);
  const buf = await zip.generateAsync({ type: "arraybuffer" });
  return buf;
}

function model(): WorkbookModel {
  return {
    activeSheet: 0,
    sheets: [
      {
        name: "Sheet1",
        rows: [
          [{ v: "a" }, { v: "b" }, { v: "c" }, { v: 0.5 }, { v: 9 }],
        ],
      },
    ],
  };
}

function makeTables() {
  // Minimal tables for the direct styleFromXf unit test (all empty).
  return {
    numFmts: {},
    fonts: [],
    fills: [],
    borders: [],
    cellXfs: [],
    sheetXml: {},
  };
}

describe("ooxmlStyles", () => {
  it("parses styles from a real styles.xml and applies them per cell (fonts/color/fill/border/align/numFmt)", async () => {
    const m = model();
    await applyStylesFromOoxml(m, await buildZip());
    const row = m.sheets[0].rows[0];

    // A1: font 1 -> bold, 微软雅黑, 14, red.
    expect(row[0].c?.bold).toBe(true);
    expect(row[0].c?.fontFamily).toBe("微软雅黑");
    expect(row[0].c?.fontSize).toBe(14);
    expect(row[0].c?.color).toEqual({ argb: "FFFF0000" });

    // B1: fill 2 -> solid yellow.
    expect(row[1].c?.fillType).toBe("pattern");
    expect(row[1].c?.fillPattern).toBe("solid");
    expect(row[1].c?.fill).toEqual({ argb: "FFFFFF00" });

    // C1: alignment center/center + wrap + bold font (xf4 uses font 1).
    expect(row[2].c?.align).toBe("center");
    expect(row[2].c?.valign).toBe("center");
    expect(row[2].c?.wrapText).toBe(true);
    expect(row[2].c?.bold).toBe(true);

    // D1: numFmt 164 -> "0.00%", all-side thin border.
    expect(row[3].c?.numFmt).toBe("0.00%");
    expect(row[3].c?.border).toBeDefined();
    expect(row[3].c?.border?.top).toEqual({ style: "thin" });
    expect(row[3].c?.border?.left).toEqual({ style: "thin" });

    // E1: s=0 (default xf) -> no style.
    expect(row[4].c).toBeUndefined();
  });

  it("styleFromXf returns undefined for an out-of-range index", () => {
    const tables = makeTables();
    expect(styleFromXf(99, tables as never)).toBeUndefined();
  });
});
