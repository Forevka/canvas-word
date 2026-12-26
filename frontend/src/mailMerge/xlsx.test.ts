import { describe, expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { formatNumber, readXlsx } from "./xlsx";

const book = (parts: Record<string, string>): Uint8Array =>
  zipSync(Object.fromEntries(Object.entries({
    "xl/workbook.xml": `<?xml version="1.0"?><workbook><sheets><sheet name="Codes" state="hidden" r:id="rId1"/><sheet name="People" r:id="rId2"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet><sheetData><row><c><v>1</v></c></row></sheetData></worksheet>`,
    ...parts,
  }).map(([name, xml]) => [name, strToU8(xml)])));

describe("an Excel workbook", () => {
  it("gives the cells of the first sheet that can be seen, as they are shown", () => {
    const bytes = book({
      "xl/sharedStrings.xml": `<sst><si><t>Name</t></si><si><t>Joined</t></si><si><r><t xml:space="preserve">Ada </t></r><r><rPr><b/></rPr><t>Brook</t></r><rPh><t>x</t></rPh></si><si><t>one_x000D_
two &amp; =1+1</t></si></sst>`,
      "xl/styles.xml": `<styleSheet><numFmts><numFmt numFmtId="164" formatCode="d\\ mmmm\\ yyyy"/><numFmt numFmtId="165" formatCode="[$€-407]\\ #,##0.00"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="14"/></cellXfs></styleSheet>`,
      "xl/worksheets/sheet2.xml": `<worksheet><sheetData>
        <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="D1" t="inlineStr"><is><t>Sum</t></is></c></row>
        <row r="3"><c r="A3" t="s"><v>2</v></c><c r="B3" s="1"><v>45000</v></c><c r="D3" s="2"><f>A1*2</f><v>1234.5</v></c></row>
        <row r="4"><c r="A4" t="s"><v>3</v></c><c r="B4" s="3"><v>45000.25</v></c><c r="C4" t="b"><v>1</v></c><c r="D4"><v>0.30000000000000004</v></c><c r="E4" t="str"><v>x</v></c></row>
      </sheetData></worksheet>`,
    });
    expect(readXlsx(bytes, "en-US")).toEqual([
      ["Name", "Joined", "", "Sum"],
      ["Ada Brook", "15 March 2023", "", "€ 1,234.50"],
      ["one\ntwo & =1+1", "3/15/2023", "TRUE", "0.3", "x"],
    ]);
    expect(readXlsx(bytes, "de-DE")[2]![1]).toBe("15.3.2023");
  });

  it("is read when every name has a prefix", () => {
    const bytes = book({ "xl/worksheets/sheet2.xml": `<x:worksheet xmlns:x="x"><x:sheetData><x:row><x:c t="inlineStr"><x:is><x:t>A</x:t></x:is></x:c><x:c><x:v>380671234567</x:v></x:c></x:row></x:sheetData></x:worksheet>` });
    expect(readXlsx(bytes)).toEqual([["A", "380671234567"]]);
  });

  it("says what is wrong with another file", () => {
    expect(() => readXlsx(strToU8("a,b"))).toThrow("not an Excel workbook");
    expect(() => readXlsx(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]))).toThrow("password");
    expect(() => readXlsx(zipSync({ "word/document.xml": strToU8("<x/>") }))).toThrow("no sheet");
  });
});

it.each([
  [1234.5, "General", "1234.5"],
  [-3, "General", "-3"],
  [7, "00000", "00007"],
  [0.256, "0.0%", "25.6%"],
  [-1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)"],
  [-0.001, "0.00", "0.00"],
  [0, '#,##0;-#,##0;"none"', "none"],
  [1234567, '#,##0.0,,"M"', "1.2M"],
  [0.5, "#.00", ".50"],
  [5551234567, "(000) 000-0000", "(555) 123-4567"],
  [12345, "0.00E+00", "1.23E+04"],
  [12, '_-* #,##0.00\\ "zł"_-', "12.00 zł"],
  [12, '"No. "@', "No. 12"],
  [45000, "yyyy-mm-dd", "2023-03-15"],
  [45000, "[$-409]ddd d mmm yy;@", "Wed 15 Mar 23"],
  [45000.5625, "h:mm AM/PM", "1:30 PM"],
  [45000.5625, "dd/mm/yyyy hh:mm", "15/03/2023 13:30"],
  [1.5, "[h]:mm:ss", "36:00:00"],
  [1, "d.m.yyyy", "1.1.1900"],
  [61, "d.m.yyyy", "1.3.1900"],
])("shows %d as %s", (value, code, shown) => {
  expect(formatNumber(value, code, { locale: "en-US" })).toBe(shown);
});

it("counts from 1904 if the workbook does", () => {
  expect(formatNumber(43538, "yyyy-mm-dd", { from1904: true })).toBe("2023-03-15");
});
