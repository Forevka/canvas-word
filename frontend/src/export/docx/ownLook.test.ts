// What a saved .docx leaves to its styles, and what has to stay beside the text.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { documentXml, makeDocx, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";
import { OwnLook } from "./ownLook";
import { writeDocx } from "./writeDocx";

const DEFAULTS = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:cs="Georgia"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault></w:docDefaults>';
const STYLES = `${DEFAULTS}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/><w:ind w:firstLine="709"/></w:pPr></w:style>`
  + '<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
  + '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
  + '<w:style w:type="table" w:styleId="Dark"><w:name w:val="Dark"/><w:tblPr/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>';
const look = new OwnLook(stylesPartXml(STYLES), undefined, false);
const p = (style: string, para: string, run: string): string => `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${para}</w:pPr><w:r><w:rPr>${run}</w:rPr><w:t>a</w:t></w:r></w:p>`;
const body = (xml: string): string => /<w:body>(.*)<\/w:body>/s.exec(look.apply(`<w:document><w:body>${xml}</w:body></w:document>`))![1]!;

describe("a saved paragraph", () => {
  it("doesn't repeat its style, those that one is based on, and the defaults", () => {
    const out = body(p("Chapter", '<w:spacing w:before="0" w:after="160"/><w:ind w:firstLine="709"/><w:jc w:val="center"/>', '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/><w:sz w:val="32"/>'));
    expect(out).not.toMatch(/w:spacing|w:ind|w:jc|w:rFonts|<w:b\/>|w:sz/);
    expect(out).toContain('<w:pStyle w:val="Chapter"/>');
  });

  it("says what differs, and only that", () => {
    const out = body(p("Chapter", '<w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/>', '<w:b w:val="0"/><w:sz w:val="40"/><w:rFonts w:ascii="Arial" w:hAnsi="Georgia"/>'));
    for (const said of ['<w:spacing w:after="0"/>', '<w:jc w:val="left"/>', '<w:b w:val="0"/>', '<w:sz w:val="40"/>', '<w:rFonts w:ascii="Arial"/>']) expect(out).toContain(said);
  });

  it("keeps bold where its style and that of the word would switch each other off", () => {
    expect(body(p("Chapter", "", '<w:rStyle w:val="Strong"/><w:b/>'))).toContain("<w:b/>");
    expect(body(p("", "", '<w:rStyle w:val="Strong"/><w:b/>'))).not.toContain("<w:b/>");
  });

  it("keeps in a table what the table's style says otherwise", () => {
    const table = (style: string): string => body(`<w:tbl><w:tblPr>${style}</w:tblPr><w:tr><w:tc>${p("", '<w:jc w:val="both"/>', '<w:sz w:val="24"/>')}</w:tc></w:tr></w:tbl>`);
    expect(table('<w:tblStyle w:val="Dark"/>')).toContain('<w:sz w:val="24"/>');
    expect(table('<w:tblStyle w:val="Dark"/>')).not.toContain("<w:jc");
    expect(table("")).not.toContain("<w:sz");
  });

  it("keeps everything where its style is unknown or only suggested", () => {
    const all = '<w:jc w:val="both"/>';
    expect(body(p("Gone", all, '<w:sz w:val="24"/>'))).toContain(all);
    expect(body(p("", `${all}<w:pPrChange w:id="1" w:author="A"><w:pPr><w:pStyle w:val="Chapter"/></w:pPr></w:pPrChange>`, ""))).toContain(all);
  });
});

it("a picture doesn't get the first line indent of the text", () => {
  const svg = strToU8('<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"/>');
  const ofPicture = (styles: string): string => {
    const { doc } = runImport(makeDocx({ "word/document.xml": documentXml(p("", "", "")), "word/styles.xml": stylesPartXml(styles) }));
    const parts = unzipSync(writeDocx({ ...doc, blocks: [...doc.blocks, { kind: "image", id: "i", revision: 0, src: "blob:svg", widthPx: 100, heightPx: 50, align: "center" }] }, { "blob:svg": svg }).bytes);
    return strFromU8(parts["word/document.xml"]!).split("<w:p>").find((x) => x.includes("wp:inline"))!;
  };
  expect(ofPicture(STYLES)).toContain('<w:ind w:firstLine="0"/>');
  expect(ofPicture(STYLES.replace('<w:ind w:firstLine="709"/>', ""))).not.toContain("<w:ind");
});

it("black text stays black where its paragraph itself is dark", () => {
  const black = '<w:color w:val="000000"/>';
  expect(body(p("", '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>', black))).toContain(black);
  expect(body(p("", "", black))).not.toContain(black);
});

it("a file follows its styles again after it was saved here", async () => {
  const file = makeDocx({ "word/document.xml": documentXml(p("", "", "") + p("Chapter", "", "")), "word/styles.xml": stylesPartXml(STYLES) });
  const { doc } = runImport(file);
  const parts = unzipSync((await runExport(doc, "docx")).bytes);
  const inBody = strFromU8(parts["word/document.xml"]!);
  expect(inBody).not.toMatch(/<w:rFonts|<w:sz |<w:jc|<w:b\/>/);
  const again = runImport((await runExport(doc, "docx")).bytes).doc;
  expect(again.blocks).toEqual(doc.blocks);
});

it("keeps a colour that is only written beside the one of the theme, and what a style of another kind says", () => {
  const theme = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:accent1><a:srgbClr val="112233"/></a:accent1></a:clrScheme></a:themeElements></a:theme>';
  const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:color w:val="1F497D" w:themeColor="accent1"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="60"/></w:rPr></w:style>';
  const of = (run: string, from = styles): string => new OwnLook(stylesPartXml(from), theme, false).apply(p("", "", run));
  expect(of('<w:color w:val="1F497D"/>')).toContain("<w:color");
  expect(of('<w:color w:val="112233"/>')).toContain("<w:color");
  expect(of('<w:color w:val="112233"/>', styles.replace("1F497D", "112233"))).not.toContain("<w:color");
  expect(of('<w:rStyle w:val="Big"/><w:sz w:val="60"/>')).toContain("<w:sz");
});

it("keeps everything where styles are based on each other in a circle", () => {
  const circle = new OwnLook(stylesPartXml('<w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="A"/></w:style>'), undefined, false);
  for (const style of ["A", "B"]) expect(circle.apply(p(style, "", '<w:b w:val="0"/>'))).toContain('<w:b w:val="0"/>');
});

it("goes through a long chain of styles once", () => {
  const many = Array.from({ length: 3000 }, (_, i) => `<w:style w:type="paragraph" w:styleId="S${i}"><w:name w:val="S${i}"/>${i ? `<w:basedOn w:val="S${i - 1}"/>` : ""}<w:rPr><w:sz w:val="${i + 2}"/></w:rPr></w:style>`).join("");
  const said = Array.from({ length: 3000 }, (_, i) => p(`S${2999 - i}`, "", `<w:sz w:val="${3001 - i}"/>`)).join("");
  expect(new OwnLook(stylesPartXml(many), undefined, false).apply(said)).not.toContain("<w:sz");
});
