// Word drops a bookmark that ends before it starts, that has only one end, or whose name or
// id is taken. What refers to it then reads "Error! Bookmark not defined." once Word updates it.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { beforeAll, describe, expect, it } from "vitest";
import type { Document, Op, Paragraph } from "@cw/shared";
import { applyOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, referenceTargets } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { insertCrossReferenceCmd } from "../../editor/referenceCommands";
import { runImport } from "../../import/docx/pipeline";
import { sampleDoc } from "../../model/sampleDoc";
import { runExport } from "../pipeline";
import { installMeasureHost } from "../shared/measureHost";

/** Everything that is wrong with the bookmarks of a file, and with what refers to them. */
async function faults(doc: Document): Promise<{ faults: string[]; names: string[]; bytes: Uint8Array }> {
  const { bytes } = await runExport(doc, "docx");
  const parts = unzipSync(bytes);
  const [out, ids, names, wanted] = [[] as string[], new Set<string>(), new Set<string>(), new Set<string>()];
  for (const file of Object.keys(parts).filter((f) => /^word\/\w+\.xml$/.test(f))) {
    const open = new Set<string>();
    const xml = strFromU8(parts[file]!);
    for (const [tag, kind] of xml.matchAll(/<w:bookmark(Start|End)\b[^>]*>/g)) {
      const id = /w:id="([^"]*)"/.exec(tag)![1]!;
      if (kind === "End") {
        if (!open.delete(id)) out.push(`${file}: ${id} ends before it starts`);
        continue;
      }
      const name = /w:name="([^"]*)"/.exec(tag)![1]!;
      if (ids.has(id)) out.push(`${file}: id ${id} is used twice`);
      if (names.has(name)) out.push(`${file}: name ${name} is used twice`);
      open.add(id), ids.add(id), names.add(name);
    }
    for (const id of open) out.push(`${file}: ${id} never ends`);
    for (const m of xml.matchAll(/<w:instrText[^>]*> ?(?:PAGE|NOTE)?REF (\S+)|w:anchor="([^"]+)"/g)) wanted.add((m[1] ?? m[2])!);
  }
  for (const name of wanted) if (!names.has(name)) out.push(`${name} is referred to but isn't there`);
  return { faults: out, names: [...names], bytes };
}

const para = (id: string, text: string, style: Partial<Paragraph["style"]> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...style },
});
const plain = (...blocks: Paragraph[]): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks,
});
const pos = (blockId: string, offset: number) => ({ blockId, offset });

describe("bookmarks in a .docx", () => {
  beforeAll(async () => {
    await installMeasureHost();
  });

  it("are sound in the sample, also when it is saved again", async () => {
    const first = await faults(sampleDoc());
    expect(first.faults).toEqual([]);
    expect(first.names.length).toBeGreaterThan(20);
    expect((await faults(runImport(first.bytes).doc)).faults).toEqual([]);
  });

  it.each(["before", "after"])("are sound with contents and a list of figures %s what they list", async (where) => {
    const b = DocumentBuilder.create();
    const lists = (): void => void b.paragraph("Contents").tableOfContents().listOfCaptions("Figure");
    if (where === "before") lists();
    b.numberHeadings();
    b.paragraph("Bridges").withStyle("Heading1").paragraph("See ").crossReference("bridge").text(" on ").crossReference("bridge", { kind: "pageRef" });
    b.shape("rect", { widthPx: 80, heightPx: 40 }).caption("Figure", "A bridge", { bookmark: "bridge" });
    b.shape("rect", { widthPx: 80, heightPx: 40 }).caption("Figure", "A tower");
    if (where === "after") lists();
    let doc = b.build();
    for (const [kind, form] of [["heading", "number"], ["heading", "text"], ["caption", "labelAndNumber"], ["caption", "page"]] as const) {
      const at = pos(doc.blocks[0]!.id, 0);
      const t = insertCrossReferenceCmd(referenceTargets(doc).find((x) => x.kind === kind)!, form)({ doc, selection: { anchor: at, focus: at } })!;
      doc = applyOps(doc, t.ops);
    }
    const once = await faults(doc);
    expect(once.faults).toEqual([]);
    expect(once.names.filter((n) => n.startsWith("_Toc")).length).toBeGreaterThan(0);
    // A heading that is new since the file was read needs a name that isn't taken.
    const back = runImport(once.bytes).doc;
    const contents = back.blocks.find((x): x is Paragraph => x.kind === "paragraph" && x.style.tocEntry !== undefined && x.style.tocEntry.tocId === undefined)!;
    const ops: Op[] = [
      { type: "insertBlock", index: back.blocks.length, block: para("new", "Costs", { namedStyle: "Heading1" }) },
      { type: "insertBlock", index: back.blocks.indexOf(contents), block: para("entry", "Costs", { tocEntry: { targetId: "new", level: 1 } }) },
    ];
    expect((await faults(applyOps(back, ops))).faults).toEqual([]);
  });

  it("are sound wherever their ends went", async () => {
    const doc = plain(para("a", "One two"), para("b", "Three"), para("c", "Four"));
    doc.bookmarks = {
      point: { start: pos("a", 3), end: pos("a", 3) },
      upToPoint: { start: pos("a", 0), end: pos("a", 3) },
      fromPoint: { start: pos("a", 3), end: pos("b", 2) },
      atEnd: { start: pos("c", 4), end: pos("c", 4) },
      turned: { start: pos("a", 5), end: pos("a", 1) },
      moved: { start: pos("c", 1), end: pos("b", 1) },
      half: { start: pos("a", 1), end: pos("gone", 0) },
    };
    const { faults: found, names, bytes } = await faults(doc);
    expect(found).toEqual([]);
    expect(names.sort()).toEqual(["atEnd", "fromPoint", "moved", "point", "turned", "upToPoint"]);
    const back = runImport(bytes).doc;
    const [a, b, c] = back.blocks.map((x) => x.id) as [string, string, string];
    expect(back.bookmarks).toMatchObject({
      point: { start: pos(a, 3), end: pos(a, 3) }, turned: { start: pos(a, 1), end: pos(a, 5) }, moved: { start: pos(b, 1), end: pos(c, 1) },
    });
  });

  it("are sound where sections end, also in the paragraph that ends one", async () => {
    const sectionBreak = (columns: number) => ({ type: "continuous" as const, props: { columns: { count: columns, gapPx: 24 } } });
    const doc = plain(para("a", "One two", { sectionBreak: sectionBreak(1) }), para("b", "", { sectionBreak: sectionBreak(2) }), para("c", "Three"));
    doc.bookmarks = {
      across: { start: pos("a", 4), end: pos("c", 2) },
      ends: { start: pos("a", 0), end: pos("a", 7) },
      follows: { start: pos("a", 7), end: pos("b", 0) },
      empty: { start: pos("b", 0), end: pos("b", 0) },
      next: { start: pos("b", 0), end: pos("c", 5) },
    };
    const { faults: found, names, bytes } = await faults(doc);
    expect(found).toEqual([]);
    expect(names.sort()).toEqual(["across", "empty", "ends", "follows", "next"]);
    const back = runImport(bytes).doc;
    const [a, b, c] = back.blocks.map((x) => x.id) as [string, string, string];
    expect(back.bookmarks).toEqual({
      across: { start: pos(a, 4), end: pos(c, 2) }, ends: { start: pos(a, 0), end: pos(a, 7) }, follows: { start: pos(a, 7), end: pos(b, 0) },
      empty: { start: pos(b, 0), end: pos(b, 0) }, next: { start: pos(b, 0), end: pos(c, 5) },
    });
  });

  it("are written once when sections share a header", async () => {
    const header = [para("h", "Report")];
    const doc = plain(para("a", "One", { sectionBreak: { type: "nextPage", props: { header } } }), para("b", "Two"));
    doc.section.header = header;
    doc.bookmarks = { title: { start: pos("h", 0), end: pos("h", 6) } };
    const { faults: found, names } = await faults(doc);
    expect([found, names]).toEqual([[], ["title"]]);
  });
});
