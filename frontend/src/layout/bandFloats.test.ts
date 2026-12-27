// @vitest-environment node
// Headers and footers leave the text its room: what floats in them takes none, and one that is
// too tall is cut. On the screen, in print and in the PDF.
import { inflateSync } from "node:zlib";
import { strFromU8, unzipSync } from "fflate";
import type { Document, ShapeBlock } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { beforeAll, describe, expect, it } from "vitest";
import { writeDocx } from "../export/docx/writeDocx";
import { renderPdf } from "../export/pdf/renderPdf";
import { installMeasureHost } from "../export/shared/measureHost";
import { CONTENT_TYPES_XML, documentXml, footerPartXml, headerPartXml, makeDocx, REL_TYPES, relsXml, simpleDocx } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { createLayoutEngine } from "./engine";
import type { Page, PlacedBlock } from "./layoutTree";

beforeAll(() => installMeasureHost());

const EMU = 9525;
const p = (text: string, inside = ""): string => `<w:p>${inside}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const LINES = Array.from({ length: 6 }, (_, i) => `Line ${i} of the letter`);

/** A blue shape, `height` px tall, with a place such as `["page", "<wp:align>right</wp:align>"]`. */
function shape(height: number, across: [string, string], down: [string, string], behind = 0): string {
  const place = (tag: string, [from, where]: [string, string]): string => `<wp:position${tag} relativeFrom="${from}">${where}</wp:position${tag}>`;
  const size = `cx="${40 * EMU}" cy="${height * EMU}"`;
  return (
    `<w:r><w:drawing><wp:anchor behindDoc="${behind}" relativeHeight="5"><wp:simplePos x="0" y="0"/>${place("H", across)}${place("V", down)}<wp:extent ${size}/><wp:wrapNone/><wp:docPr id="1" name="side"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  );
}
/** The same as `shape`, but text runs beside it. */
const square = (height: number, across: [string, string]): string => shape(height, across, ["paragraph", at(0)]).replace("<wp:wrapNone/>", `<wp:wrapSquare wrapText="bothSides"/>`);
const vml = (style: string, more = ""): string => `<w:r><w:pict><v:rect style="position:absolute;width:30pt;${style}" fillcolor="#0000ff">${more}</v:rect></w:pict></w:r>`;
const at = (px: number): string => `<wp:posOffset>${px * EMU}</wp:posOffset>`;

/** A page of 800 by 1000 px with margins of 100, and 50 to the header and the footer. */
function letter(header: string, footer = p("Foot"), lines = LINES): Document {
  const file = makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(
      lines.map((l) => p(l)).join("") +
        `<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/><w:pgSz w:w="12000" w:h="15000"/><w:pgMar w:top="1500" w:right="1500" w:bottom="1500" w:left="1500" w:header="750" w:footer="750"/></w:sectPr>`,
    ),
    "word/_rels/document.xml.rels": relsXml([{ id: "h", type: REL_TYPES.header, target: "header1.xml" }, { id: "f", type: REL_TYPES.footer, target: "footer1.xml" }]),
    "word/header1.xml": headerPartXml(header),
    "word/footer1.xml": footerPartXml(footer),
  });
  return runImport(file).doc;
}
const layout = (doc: Document, rawBand?: "header"): Page[] => createLayoutEngine().layout(doc, undefined, rawBand ? { rawBand } : {}).pages;
const textOf = (blocks: PlacedBlock[] = []): string[] => blocks.flatMap((b) => b.lines.map((l) => l.fragments.map((f) => f.text).join("")));
const bottomOf = (blocks: PlacedBlock[] = []): number => Math.max(...blocks.flatMap((b) => b.lines.map((l) => b.y + l.y + l.height)));
/** What the PDF draws on its only page. */
async function pageOfPdf(doc: Document): Promise<string> {
  const file = Buffer.from((await renderPdf(doc)).bytes);
  const streams: string[] = [];
  for (let i = file.indexOf("stream\n"); i >= 0; i = file.indexOf("stream\n", i + 7)) {
    try {
      streams.push(inflateSync(file.subarray(i + 7)).toString("latin1"));
    } catch {
      // Not packed.
    }
  }
  const pages = streams.filter((s) => s.includes("BT"));
  expect(pages).toHaveLength(1);
  return pages[0]!;
}
const floatOf = (blocks: PlacedBlock[] = []): PlacedBlock => blocks.find((b) => b.shape)!;

describe("a shape in front of or behind the text of a header or footer", () => {
  it.each([[0, "in front"], [1, "behind"]])("takes no room, however tall it is (%i, %s)", (behind) => {
    const tall = shape(1300, ["column", at(-50)], ["paragraph", at(-20)], behind);
    const pages = layout(letter(p("Letterhead", tall), p("Foot", tall)));
    const plain = layout(letter(p("Letterhead")));
    expect(pages).toHaveLength(1);
    expect(textOf(pages[0]!.blocks)).toEqual(LINES);
    expect(pages[0]!.contentTopPx).toBe(plain[0]!.contentTopPx);
    expect(pages[0]!.contentBottomPx).toBe(plain[0]!.contentBottomPx);
    expect(floatOf(pages[0]!.header)).toMatchObject({ x: 50, y: 30, shape: { height: 1300, [behind ? "behind" : "front"]: true } });
  });

  it("stands where the page, the margins or an alignment put it, and is saved as it was", () => {
    const doc = letter(p("Letterhead", shape(100, ["page", "<wp:align>right</wp:align>"], ["page", at(7)])), p("Foot", shape(60, ["margin", "<wp:align>center</wp:align>"], ["page", "<wp:align>bottom</wp:align>"])));
    const [page] = layout(doc);
    expect(floatOf(page!.header)).toMatchObject({ x: 760, y: 7 });
    expect(floatOf(page!.footer)).toMatchObject({ x: 380, y: 940 });
    const parts = unzipSync(writeDocx(doc).bytes);
    const saved = (kind: string): string => strFromU8(parts[Object.keys(parts).find((k) => k.startsWith(`word/${kind}`))!]!);
    expect(saved("header")).toMatch(/<wp:positionH relativeFrom="page"><wp:align>right</);
    expect(saved("footer")).toMatch(/<wp:positionV relativeFrom="page"><wp:align>bottom</);

    (doc.section.footer!.find((b) => b.kind === "shape") as ShapeBlock).anchor!.offsetYPx = 900;
    expect(strFromU8(Object.entries(unzipSync(writeDocx(doc).bytes)).find(([k]) => k.startsWith("word/footer"))![1])).toContain(`<wp:posOffset>${900 * EMU}<`);
  });

  it("stands where each page has its edge, whatever the sizes, also in a document that was kept", () => {
    const header = p("Letterhead", shape(30, ["page", "<wp:align>right</wp:align>"], ["paragraph", at(0)]) + square(30, ["margin", "<wp:align>center</wp:align>"]));
    const doc = JSON.parse(JSON.stringify(letter(header))) as Document;
    const third = doc.blocks[2]!;
    if (third.kind === "paragraph") third.style.sectionBreak = { type: "nextPage", props: { pageWidthPx: 800 } };
    doc.section.pageWidthPx = 1200;
    expect(layout(doc).map((page) => page.header!.filter((b) => b.shape).map((b) => b.x))).toEqual([[760, 380], [1160, 580]]);
  });

  it("lies under the text of the page in the PDF", async () => {
    const page = await pageOfPdf(letter(p("Letterhead", shape(1300, ["page", at(100)], ["page", at(0)]))));
    const blue = page.indexOf("0 0 1 scn");
    expect(blue).toBeGreaterThan(0);
    // Only the header's own text comes before it.
    expect(page.slice(0, blue).split("BT")).toHaveLength(2);
  });
});

describe("a shape from an old file (VML) in a header", () => {
  it("floats where it says", () => {
    const [page] = layout(letter(p("Letterhead", vml("margin-left:-37.5pt;margin-top:-15pt;height:900pt;z-index:-251658240"))));
    expect(floatOf(page!.header)).toMatchObject({ x: 50, y: 30, shape: { height: 1200, behind: true } });
    expect(textOf(page!.blocks)).toEqual(LINES);
    const [other] = layout(letter(p("Letterhead", vml("height:75pt;z-index:1;mso-position-horizontal:right;mso-position-horizontal-relative:margin;margin-top:15pt;mso-position-vertical-relative:page"))));
    expect(floatOf(other!.header)).toMatchObject({ x: 660, y: 20, shape: { front: true } });
  });

  it("has text beside it", () => {
    const [page] = layout(letter(p("Letterhead", vml("height:15pt;margin-left:0", `<w10:wrap type="square"/>`))));
    expect(page!.header!.find((b) => b.lines.length > 0)).toMatchObject({ x: 150, y: 50 });
  });
});

describe("a shape with text beside it in a header", () => {
  it.each([[0, 100, 150], [500, 600, 100]])("leaves the text its height (at %i px)", (offset, x, textX) => {
    const [page] = layout(letter(p("Letterhead", square(40, ["column", at(offset)]))));
    expect(floatOf(page!.header)).toMatchObject({ x, y: 50 });
    expect(page!.header!.find((b) => b.lines.length > 0)).toMatchObject({ x: textX, y: 50 });
    expect(page!.contentTopPx).toBe(100);
  });

  it("two stand side by side, and the text of the page runs beside them", () => {
    const [page] = layout(letter(p("Letterhead", square(90, ["column", at(0)]) + square(80, ["column", at(60)]))));
    expect(page!.header!.filter((b) => b.shape).map((b) => [b.x, b.y])).toEqual([[100, 50], [160, 50]]);
    expect(page!.contentTopPx).toBe(100);
    expect(textOf(page!.blocks)).toEqual(LINES);
    const starts = page!.blocks.flatMap((b) => b.lines.map((l) => [b.y + l.y, b.x + l.fragments[0]!.x]));
    expect(starts[0]).toEqual([100, 210]);
    expect(starts.filter(([y]) => y! >= 140).every(([, x]) => x === 100)).toBe(true);
  });

  it("so does text that goes on to the next page", () => {
    const pages = layout(letter(p("Letterhead", square(90, ["column", at(0)])), undefined, ["word ".repeat(1500)]));
    expect(pages.length).toBeGreaterThan(1);
    for (const { blocks } of pages) expect(blocks[0]!.x + blocks[0]!.lines[0]!.fragments[0]!.x).toBe(150);
  });

  it("the text of the page runs on both sides of one in the middle", () => {
    const [page] = layout(letter(p("Letterhead", square(90, ["column", at(280)])), undefined, ["word ".repeat(60)]));
    const starts = page!.blocks[0]!.lines[0]!.fragments.map((f) => page!.blocks[0]!.x + f.x);
    expect(Math.min(...starts)).toBe(100);
    expect(starts).toContain(430);
    expect(starts.some((x) => x > 380 && x < 430)).toBe(false);
  });

  it("one in the side margin takes nothing from the text", () => {
    const [page] = layout(letter(p("Letterhead", square(900, ["page", at(20)]))));
    expect(floatOf(page!.header)).toMatchObject({ x: 20, y: 50 });
    expect(page!.header!.find((b) => b.lines.length > 0)).toMatchObject({ x: 100, y: 50 });
    expect(page!.blocks[0]!.lines[0]!.fragments[0]!.x).toBe(0);
  });

  it("is written as it was read", () => {
    const header = p("Letterhead", square(40, ["page", at(20)]));
    const saved = strFromU8(unzipSync(writeDocx(letter(header)).bytes)["word/header1.xml"]!);
    expect(saved).toContain('<wp:positionH relativeFrom="page">');
    expect(saved).toContain("<wp:wrapSquare");
  });

  it("doesn't take the page if it is as tall as that", () => {
    const pages = layout(letter(p("Letterhead", square(1300, ["column", at(-50)]))));
    expect(pages).toHaveLength(1);
    expect(textOf(pages[0]!.blocks)).toEqual(LINES);
    expect(textOf(pages[0]!.header)).toEqual(["Letterhead"]);
  });
});

describe("a header's picture that hangs into the page", () => {
  const logo = square(160, ["column", at(0)]); // from 50 to 210
  const row = (text: string, trPr = ""): string => `<w:tr>${trPr}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc></w:tr>`;
  const withBody = (body: Document["blocks"]): Page[] => layout({ ...letter(p("Head", logo)), blocks: body });
  const tableOf = (rows: string): Document["blocks"] => runImport(simpleDocx(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`)).doc.blocks;

  it.each([["a long table", ""], ["one that repeats its first row", "<w:trPr><w:tblHeader/></w:trPr>"]])("has %s begin below it on every page", (_, header) => {
    const pages = withBody(tableOf(row("first", header) + Array.from({ length: 120 }, (_, i) => row(`row ${i}`)).join("")));
    expect(pages.length).toBeGreaterThan(2);
    for (const page of pages) expect(Math.min(...page.blocks.map((b) => b.y))).toBeGreaterThanOrEqual(210);
  });

  it("has a picture begin below it that goes on to the next page, unless that one is too tall", () => {
    const text = letter("", "", Array.from({ length: 30 }, (_, i) => `Line ${i}`)).blocks;
    const picture = (heightPx: number) => ({ kind: "image" as const, id: "picture", revision: 0, src: "x", widthPx: 100, heightPx, align: "left" as const });
    const place = (heightPx: number): (number | undefined)[] => withBody([...text, picture(heightPx)]).map((page) => page.blocks.find((b) => b.blockId === "picture")?.y);
    expect(place(400)).toEqual([undefined, 210]);
    expect(place(750)).toEqual([undefined, 100]);
  });
});

it("limits the places of old Word shapes to what Word reads", () => {
  const xml = (style: string): string => strFromU8(unzipSync(writeDocx(letter(p("Head", vml(style)))).bytes)["word/header1.xml"]!);
  const far = xml("height:30pt;margin-left:99999999pt;margin-top:-99999999pt;z-index:1e30");
  expect(far).toContain('relativeHeight="2147483647"');
  expect(far).toContain("<wp:posOffset>2147483647</wp:posOffset>");
  expect(far).toContain("<wp:posOffset>-2147483647</wp:posOffset>");
});

describe("a header or footer that is taller than the page", () => {
  const many = (name: string): string => Array.from({ length: 90 }, (_, i) => p(`${name} ${i}`)).join("");

  it.each([["header", many("H"), p("Foot")], ["footer", p("Head"), many("F")], ["both", many("H"), many("F")]])("leaves room for the text (%s)", (_, header, footer) => {
    const pages = layout(letter(header, footer));
    expect(pages.length).toBeLessThanOrEqual(2);
    const [page] = pages;
    expect(textOf(page!.blocks).length).toBeGreaterThanOrEqual(5);
    expect(pages.flatMap((pg) => textOf(pg.blocks))).toEqual(LINES);
    // As much of it shows as Word shows, from its first line on, and none of it lies on the text.
    for (const band of [page!.header, page!.footer]) {
      if (textOf(band).length === 1) continue;
      expect(textOf(band)[0]).toMatch(/ 0$/);
      expect(bottomOf(band) - Math.min(...band!.map((b) => b.y))).toBeGreaterThan(370);
      expect(bottomOf(band) - Math.min(...band!.map((b) => b.y))).toBeLessThanOrEqual(400.5);
    }
    expect(bottomOf(page!.header)).toBeLessThanOrEqual(page!.contentTopPx + 0.5);
    expect(Math.min(...page!.footer!.map((b) => b.y))).toBeGreaterThanOrEqual(page!.contentBottomPx - 0.5);
  });

  it("leaves room for a line where they stand far from the edges of the page", () => {
    const doc = letter(many("H"), many("F"));
    Object.assign(doc.section, { headerDistancePx: 200, footerDistancePx: 200 });
    for (const page of layout(doc)) {
      expect(textOf(page.blocks).length).toBeGreaterThan(0);
      expect(bottomOf(page.blocks)).toBeLessThanOrEqual(page.contentBottomPx + 0.5);
      expect(Math.min(...page.footer!.map((b) => b.y))).toBeGreaterThanOrEqual(page.contentBottomPx - 0.5);
      expect(page.contentBottomPx).toBeLessThan(800);
    }
  });

  it("has its fill and its borders only where it has text", async () => {
    const box = `<w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="FF0000"/><w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr><w:shd w:val="clear" w:fill="FFFF00"/></w:pPr>`;
    const doc = letter(p("word ".repeat(1500), box));
    const [page] = layout(doc);
    const [block] = page!.header!;
    expect(block!.y + block!.paraDecor!.height).toBeLessThanOrEqual(page!.contentTopPx);
    expect(Object.keys(block!.paraDecor!.borders!)).toEqual(["top"]);
    const drawn = await pageOfPdf(doc);
    expect(drawn.indexOf("1 1 0 scn")).toBeLessThan(drawn.indexOf("BT"));
  });

  it("shows the lines that fit of a row that is taller than the page, also beside a merged cell", () => {
    const lines = Array.from({ length: 90 }, (_, i) => p(`L ${i}`)).join("");
    const cell = (merge: string, inside: string): string => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${merge}</w:tcPr>${inside}</w:tc>`;
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell('<w:vMerge w:val="restart"/>', lines)}${cell("", p("first"))}</w:tr><w:tr>${cell("<w:vMerge/>", p(""))}${cell("", lines)}</w:tr></w:tbl>${p("")}`;
    const [page] = layout(letter(table));
    const { rows, y, height } = page!.header![0]!.table!;
    expect(textOf(page!.blocks)).toEqual(LINES);
    expect(rows).toHaveLength(2);
    expect(y + height).toBeLessThanOrEqual(page!.contentTopPx + 0.5);
    for (const c of rows.flatMap((r) => r.cells)) {
      expect(c.y + c.height).toBeLessThanOrEqual(page!.contentTopPx + 0.5);
      expect(bottomOf(c.blocks)).toBeLessThanOrEqual(page!.contentTopPx + 0.5);
    }
    expect(textOf(rows[0]!.cells[0]!.blocks).length).toBeGreaterThan(15);
    expect(textOf(rows[1]!.cells.at(-1)!.blocks).length).toBeGreaterThan(15);
  });

  it("is there in full while it is edited", () => {
    const doc = letter(many("H"));
    expect(textOf(layout(doc, "header")[0]!.header)).toHaveLength(90);
    expect(doc.section.header!.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : ""))).toHaveLength(90);
  });

  it("is shown whole as long as a line of the text fits", () => {
    const [page] = layout(letter(Array.from({ length: 35 }, (_, i) => p(`H ${i}`)).join("")));
    expect(textOf(page!.header)).toHaveLength(35);
    expect(textOf(page!.blocks).length).toBeGreaterThan(0);
  });
});
