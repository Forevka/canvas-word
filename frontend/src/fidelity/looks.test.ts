// A file that is opened and saved without a change has the same lines and pages in Word. Word
// isn't here to ask, so this compares what it lays out with (looks.ts). Your own files:
//
//   FIDELITY_FILES=a.docx,b.docx npx vitest run src/fidelity/looks.test.ts
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { describe, expect, it } from "vitest";
import { runExport } from "../export/pipeline";
import { CONTENT_TYPES_XML, documentXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { CORPUS } from "./corpus";
import { lookDifferences } from "./looks";

async function differences(original: Uint8Array): Promise<string[]> {
  const { doc, media } = runImport(original, undefined, { collectMediaBytes: true });
  const stored = JSON.parse(JSON.stringify(doc)) as typeof doc; // as it is kept and shared
  const saved = await runExport(stored, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])));
  return [...lookDifferences(original, saved.bytes)].map(([what, { count, example }]) => `${what} (${count}): ${example}`);
}
/** The spacing of a paragraph that holds a picture isn't in the model. */
const known = (d: string): boolean => /^p (?:before|after|line) .*"\ufffc"/.test(d);

const real = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`../import/docx/__fixtures__/${name}.docx`, import.meta.url)));

describe("a saved file looks in Word like the one opened", () => {
  it.each([
    ...Object.entries(CORPUS),
    ...["real-word-basic", "real-word-chapter-headers"].map((name) => [name, () => real(name)] as const),
  ])("%s", async (_name, make) => {
    expect((await differences(make())).filter((d) => !known(d))).toEqual([]);
  });

  for (const file of process.env.FIDELITY_FILES?.split(",") ?? []) it(basename(file), async () => console.log([basename(file), ...(await differences(new Uint8Array(readFileSync(file))))].join("\n   ")));

  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>';
  const TABLES = '<w:style w:type="table" w:default="1" w:styleId="T"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';
  const file = (body: string, styles = "", numbering = "", settings = ""): Uint8Array => makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(`${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`),
    "word/_rels/document.xml.rels": relsXml([
      { id: "rS", type: REL_TYPES.styles, target: "styles.xml" }, { id: "rN", type: REL_TYPES.numbering, target: "numbering.xml" },
      { id: "rO", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings", target: "settings.xml" }, { id: "rP", type: REL_TYPES.image, target: "media/p.png" },
    ]),
    "word/styles.xml": `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="220" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>${NORMAL}${TABLES}${styles}</w:styles>`,
    "word/numbering.xml": `<w:numbering ${NS}>${numbering}</w:numbering>`,
    "word/settings.xml": `<w:settings ${NS}>${settings}</w:settings>`,
    "word/media/p.png": PNG_1PX,
  });
  const p = (text: string, pPr = "", rPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr>${text && `<w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r>`}</w:p>`;
  const of = (id: string): string => `<w:pStyle w:val="${id}"/>`;
  const BREAK = '<w:r><w:br w:type="page"/></w:r>';
  const cell = (inside: string, tcPr = ""): string => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inside}</w:tc>`;
  const table = (tblPr: string, rows: string[], columns = 2): string => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>${p("")}`;
  const picture = (place: "inline" | "anchor", inside = ""): string =>
    `<w:r><w:drawing><wp:${place} ${place === "anchor" ? 'distT="0" distB="0" distL="114300" distR="228600" simplePos="0" relativeHeight="7" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"' : ""}>${place === "anchor" ? `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>190500</wp:posOffset></wp:positionV>` : ""}<wp:extent cx="952500" cy="476250"/>${inside}<wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:${place}></w:drawing></w:r>`;

  const ON = { p: '<w:keepNext/><w:keepLines/><w:widowControl w:val="0"/><w:contextualSpacing/><w:snapToGrid w:val="0"/><w:spacing w:before="200" w:after="300" w:line="400" w:lineRule="exact"/><w:ind w:left="500" w:right="600" w:firstLine="300"/><w:jc w:val="center"/>', r: '<w:b/><w:caps/><w:spacing w:val="40"/><w:w w:val="150"/><w:kern w:val="20"/><w:vertAlign w:val="superscript"/><w:sz w:val="40"/>' };
  const OFF = { p: '<w:keepNext w:val="0"/><w:keepLines w:val="0"/><w:widowControl/><w:contextualSpacing w:val="0"/><w:snapToGrid/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/>', r: '<w:b w:val="0"/><w:caps w:val="0"/><w:spacing w:val="0"/><w:w w:val="100"/><w:kern w:val="0"/><w:vertAlign w:val="baseline"/><w:sz w:val="20"/>' };
  const SWITCHED = `<w:style w:type="paragraph" w:styleId="On"><w:name w:val="On"/><w:pPr>${ON.p}</w:pPr></w:style><w:style w:type="paragraph" w:styleId="Off"><w:name w:val="Off"/><w:basedOn w:val="On"/><w:pPr>${OFF.p}</w:pPr></w:style><w:style w:type="character" w:styleId="C"><w:name w:val="C"/><w:rPr>${ON.r}</w:rPr></w:style>`;
  const LEVELS = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:tabs><w:tab w:val="num" w:pos="900"/></w:tabs><w:ind w:left="1000" w:hanging="300"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\uf0b7"/><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const item = (level = 0): string => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`;
  const BANDS = '<w:style w:type="table" w:styleId="G"><w:name w:val="Bands"/><w:basedOn w:val="T"/><w:pPr><w:spacing w:after="80"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr><w:tcPr><w:tcMar><w:left w:w="300" w:type="dxa"/></w:tcMar></w:tcPr></w:tblStylePr></w:style>';
  const LINES = (inside: string): string => `<w:tblBorders>${["top", "left", "bottom", "right"].map((e) => `<w:${e} w:val="single" w:sz="4"/>`).join("")}<w:insideH w:val="${inside}" w:sz="4"/><w:insideV w:val="${inside}" w:sz="4"/></w:tblBorders>`;
  const COMPAT = '<w:compat><w:spaceForUL/><w:doNotExpandShiftReturn/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';

  it.each<[string, Uint8Array]>([
    ["what a paragraph or text says against its style", file(
      p("on", of("On")) + p("off", of("On") + OFF.p) + p("style off", of("Off")) + p("direct", ON.p, ON.r) + p("c", "", '<w:rStyle w:val="C"/>') + p("c off", "", `<w:rStyle w:val="C"/>${OFF.r}`) + p("spread", '<w:jc w:val="distribute"/>') + p("", "<w:rPr><w:sz w:val=\"60\"/></w:rPr>"), SWITCHED)],
    ["lists", file(
      p("a", item()) + p("b", item(1)) + p("c", `${item()}<w:ind w:left="200"/>`) + p("d", `${item()}<w:ind w:left="1800" w:firstLine="100"/>`) + p("e", of("L")) + p("f", of("L") + '<w:numPr><w:numId w:val="0"/></w:numPr>') + p("", `${item()}<w:rPr><w:sz w:val="48"/></w:rPr>`),
      `<w:style w:type="paragraph" w:styleId="L"><w:name w:val="L"/><w:pPr>${item()}<w:ind w:left="3000"/></w:pPr></w:style>`, LEVELS)],
    ["a table's style, widths, heights and cells", file(
      table('<w:tblStyle w:val="G"/><w:tblW w:w="5000" w:type="pct"/><w:tblLook w:val="0420"/>', [cell(p("a"), '<w:tcW w:w="1500" w:type="dxa"/>') + cell(p("b")), cell(p("c")) + cell(p("d", "", '<w:sz w:val="20"/>'))]) +
      table('<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>', [`<w:trPr><w:cantSplit/><w:trHeight w:val="900"/></w:trPr>${cell(p("a"))}${cell(p("b"), '<w:vMerge w:val="restart"/>')}`, `<w:trPr><w:trHeight w:val="700" w:hRule="exact"/></w:trPr>${cell(p("c"))}${cell(p("", '<w:keepNext/><w:spacing w:after="500"/>'), '<w:tcMar><w:top w:w="90" w:type="dxa"/></w:tcMar><w:vMerge/>')}`]) +
      table("", [`<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="2000" w:type="dxa"/></w:trPr>${cell(p("a"))}`, cell(p("b")) + cell(p("c"))]), BANDS)],
    ["rows and cells with lines and padding of their own", file(
      table(`<w:tblW w:w="0" w:type="auto"/>${LINES("single")}<w:tblCellMar><w:left w:w="60" w:type="dxa"/></w:tblCellMar>`, [
        cell(p("a")) + cell(p("b"), '<w:tcBorders><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders>'),
        `<w:tblPrEx>${LINES("none")}<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPrEx>${cell(p("c"))}${cell(p("d"))}`,
        `<w:tblPrEx><w:jc w:val="right"/><w:tblInd w:w="300" w:type="dxa"/></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr>${cell(p("e"), '<w:tcBorders><w:left w:val="nil"/></w:tcBorders><w:vMerge w:val="restart"/>')}${cell(p("f"))}`,
        cell(p(""), '<w:tcBorders><w:left w:val="nil"/></w:tcBorders><w:vMerge/>') + cell(p("g")),
      ]))],
    ["page breaks", file(
      p("one") + `<w:p>${BREAK}</w:p>` + table("", [cell(p("t"))], 1) + `<w:p><w:pPr><w:spacing w:after="200"/></w:pPr><w:r><w:t>end</w:t></w:r>${BREAK}</w:p>` + p("next") + `<w:p>${BREAK}<w:r><w:t>first</w:t></w:r></w:p>` + `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>${BREAK}${picture("inline")}</w:p>` + `<w:p><w:r><w:t>a</w:t></w:r>${BREAK}<w:r><w:t>b</w:t></w:r></w:p>`)],
    ["sections", file(
      p("one") + p("", '<w:sectPr><w:type w:val="continuous"/></w:sectPr>') + table("", [cell(p("t"))], 1) + p("", '<w:sectPr><w:type w:val="continuous"/></w:sectPr>') + `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr>${picture("inline")}</w:p>` + p("two"))],
    ["pictures", file(
      `<w:p><w:pPr><w:keepNext/><w:ind w:left="700"/></w:pPr>${picture("inline")}</w:p>` + p("caption") +
      `<w:p><w:r><w:t>before</w:t></w:r>${picture("anchor", '<wp:wrapSquare wrapText="right"/>')}<w:r><w:t>after</w:t></w:r></w:p>` +
      `<w:p>${picture("anchor", '<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/>')}</w:p>` + `<w:p>${picture("anchor", "<wp:wrapNone/>")}<w:r><w:t>over</w:t></w:r></w:p>`)],
    ["a heading and a caption that aren't kept with their picture", file(
      p("Map", of("H")) + `<w:p>${picture("inline")}</w:p>` + p("Figure 1", of("Cap")) + table("", [cell(p("t"))], 1).replace(p(""), "") + p("Table 1", of("Cap")),
      '<w:style w:type="paragraph" w:styleId="H"><w:name w:val="heading 1"/></w:style><w:style w:type="paragraph" w:styleId="Cap"><w:name w:val="caption"/></w:style>')],
    ["settings", file(p("a"), "", "", `<w:autoHyphenation/><w:defaultTabStop w:val="500"/><w:characterSpacingControl w:val="doNotCompress"/>${COMPAT}`)],
  ])("%s", async (_name, original) => {
    expect((await differences(original)).filter((d) => !known(d))).toEqual([]);
  });
});
