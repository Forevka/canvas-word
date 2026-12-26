import { compareDocuments, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, everyBlock, textOfRuns, type Block, type CharStyle, type CompareChange, type Document, type Paragraph, type ParaStyle, type Run, type SectionProps, type TableBlock } from "@cw/shared";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { resolveImages } from "../../export/exportDocument";
import { PNG_1PX } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { sampleDoc } from "../../model/sampleDoc";
import { runExport } from "./exportReview";
import { child, elsOf, isEl, make, parsePart, without, writePart, type XmlChild, type XmlEl } from "./xml";

let n = 0;
const run = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...style } });
const p = (content: string | Run[], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `p${n++}`, revision: 0, runs: typeof content === "string" ? [run(content)] : content, style: { ...DEFAULT_PARA_STYLE, ...style } });
const table = (...rows: string[][]): TableBlock => ({ kind: "table", id: `t${n++}`, revision: 0, rows: rows.map((r) => ({ cells: r.map((c) => ({ id: `c${n++}`, blocks: [p(c)] })) })) });
const image = (src: string): Block => ({ kind: "image", id: `i${n++}`, revision: 0, src, widthPx: 100, heightPx: 80, align: "left" });
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ section: SECTION, blocks, ...more });

/** What Word makes of a file when it accepts or rejects everything, worked out on the XML. */
function settle(bytes: Uint8Array, how: "accept" | "reject"): Uint8Array {
  const [gone, stays] = how === "accept" ? [["w:del", "w:moveFrom"], ["w:ins", "w:moveTo"]] : [["w:ins", "w:moveTo"], ["w:del", "w:moveFrom"]];
  const old = (props: XmlEl | undefined, tag: string): void => {
    const change = child(props, tag);
    if (!change) return;
    if (how === "reject") {
      const keep = tag === "w:pPrChange" ? elsOf(props!).filter((c) => c.tagName === "w:rPr" || c.tagName === "w:sectPr") : [];
      props!.children = [...(elsOf(change)[0]?.children ?? []), ...keep];
    } else without(props!, tag);
  };
  const inside = (nodes: XmlChild[]): XmlChild[] => nodes.flatMap((c): XmlChild[] => {
    if (!isEl(c)) return [c];
    if (gone.includes(c.tagName) || /^w:move(?:From|To)Range/.test(c.tagName)) return [];
    if (stays.includes(c.tagName)) return inside(c.children);
    if (c.tagName === "w:delText") c.tagName = "w:t";
    if (c.tagName === "w:delInstrText") c.tagName = "w:instrText";
    if (c.tagName === "w:r") old(child(c, "w:rPr"), "w:rPrChange");
    c.children = c.tagName === "w:pPr" ? c.children : inside(c.children);
    return [c];
  });
  const story = (nodes: XmlChild[]): XmlChild[] => {
    const out: XmlChild[] = [];
    let open: XmlChild[] = [];
    for (const c of nodes) {
      if (!isEl(c)) { out.push(c); continue; }
      if (c.tagName === "w:p") {
        const pPr = child(c, "w:pPr");
        const mark = child(pPr, "w:rPr");
        const ends = elsOf(mark ?? make("")).some((x) => gone.includes(x.tagName));
        const content = inside(c.children.filter((x) => x !== pPr));
        if (ends) { open.push(...content); continue; }
        old(pPr, "w:pPrChange");
        if (mark) without(mark, "w:ins", "w:del", "w:moveFrom", "w:moveTo");
        c.children = [...(pPr ? [pPr] : []), ...open, ...content];
        open = [];
      } else if (c.tagName === "w:tbl") {
        c.children = c.children.filter((r) => !isEl(r) || r.tagName !== "w:tr" || !elsOf(child(r, "w:trPr") ?? make("")).some((x) => gone.includes(x.tagName)));
        for (const tr of elsOf(c)) without(child(tr, "w:trPr") ?? make(""), "w:ins", "w:del");
        for (const tr of elsOf(c).filter((x) => x.tagName === "w:tr")) for (const tc of elsOf(tr).filter((x) => x.tagName === "w:tc")) tc.children = story(tc.children);
        if (!elsOf(c).some((x) => x.tagName === "w:tr")) continue;
      } else if (c.tagName === "w:sdt" || c.tagName === "w:sdtContent") c.children = story(c.children);
      out.push(c);
    }
    expect(open.filter((x) => isEl(x) && x.tagName === "w:r")).toEqual([]);
    return out;
  };
  const parts = unzipSync(bytes);
  for (const name of Object.keys(parts)) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)) continue;
    const root = parsePart(strFromU8(parts[name]!), name);
    const top = elsOf(root).find((e) => !e.tagName.startsWith("?"))!;
    for (const s of name.includes("document") ? elsOf(top).filter((e) => e.tagName === "w:body") : name.includes("notes") ? elsOf(top) : [top]) s.children = story(s.children);
    const text = writePart(root);
    expect(text).not.toMatch(/w:(?:ins|del|moveFrom|moveTo|delText|rPrChange|pPrChange)\b/);
    parts[name] = strToU8(text);
  }
  return zipSync(parts);
}

const IMAGES = { red: PNG_1PX, blue: Uint8Array.from([...PNG_1PX, 0]) };
/** Without the table of contents, which is made from the rest and has no tracked changes. */
const read = (bytes: Uint8Array): Document => {
  const { doc: d } = runImport(bytes, undefined, { collectMediaBytes: true });
  return { ...d, blocks: d.blocks.filter((b) => b.kind !== "paragraph" || (!b.style.tocEntry && !/\t\d+$/.test(textOfRuns(b.runs)))) };
};
const looked = (d: Document): Record<string, string> => Object.fromEntries([...everyBlock(d.blocks)].flatMap((b) => (b.kind === "image" ? [[b.src, b.src.slice(-60)]] : [])));
async function check(a: Document, b: Document): Promise<{ xml: (part: string) => string; warnings: string[]; bytes: Uint8Array }> {
  const { doc: all, changes, marks } = compareDocuments(a, b);
  const { bytes, warnings } = await runExport(all, "docx", IMAGES, undefined, undefined, undefined, { changes, marks, author: { id: "x", firstName: "Offer v2", lastName: "" }, at: Date.UTC(2026, 2, 1) });
  for (const [how, plain] of [["reject", a], ["accept", b]] as const) {
    const [settled, wanted] = [read(settle(bytes, how)), read((await runExport(plain, "docx", IMAGES)).bytes)];
    const left = compareDocuments(wanted, settled, { imageKeys: { ...looked(wanted), ...looked(settled) } }).changes.filter((c: CompareChange) => c.kind !== "other" && c.after !== "☒"); // a check box has its own font
    expect({ how, left }).toEqual({ how, left: [] });
    expect(ownTexts(settled)).toEqual(ownTexts(wanted));
  }
  const parts = unzipSync(bytes);
  for (const name of Object.keys(parts)) if (/\.xml$/.test(name)) expect(strFromU8(parts[name]!)).not.toContain("_cwrev");
  return { bytes, xml: (part) => strFromU8(parts[`word/${part}.xml`]!), warnings: warnings.map((w) => w.code) };
}
/** Without the numbers and references that are worked out: until Word updates them, they are
 *  those of the comparison. */
const ownTexts = (d: Document): string[] => {
  const workedOut = (id: string | undefined): boolean => id !== undefined && /^(?:SEQ|REF|PAGEREF|CITATION)$/.test(d.fields?.[id]?.name ?? "");
  return texts([...everyBlock(d.blocks)].map((b) => (b.kind === "paragraph" ? { ...b, runs: b.runs.filter((r) => !workedOut(r.style.fieldId)) } : b)));
};
const texts = (blocks: Block[]): string[] => [...everyBlock(blocks)].flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : []));

describe("a comparison for Word", () => {
  it("has words, paragraphs, formatting and tables as tracked changes, by the name of the version", async () => {
    const { xml, warnings } = await check(
      doc([p("The fee is 100 euro."), p("This goes."), p("Look at me"), table(["Item", "Price"], ["Chair", "10"], ["Table", "20"]), p("End.")]),
      doc([p("The fee is 120 euro."), p([run("Look at "), run("me", { bold: true })], { align: "center" }), p("Something new comes here."), table(["Item", "Price"], ["Chair", "12"], ["Rug", "7"], ["Lamp", "9"]), p("End.")]),
    );
    expect(xml("document")).toMatch(/<w:ins w:id="\d+" w:author="Offer v2" w:date="2026-03-01T00:00:00Z">/);
    expect(xml("document")).toContain("<w:pPrChange");
    expect(xml("document")).toContain("<w:rPrChange");
    expect(xml("document")).toMatch(/<w:trPr>.*?<w:ins /);
    expect(warnings).toEqual([]);
  });

  it("can have its last paragraph changed, though Word can't do without one", async () => {
    await check(doc([p("One."), p("Two.")]), doc([p("One.")]));
    await check(doc([p("One.")]), doc([p("One."), p("Two.", { align: "right" })]));
    await check(doc([p("One.", { align: "center" }), p("Two, which is left.")]), doc([p("One.", { align: "center" }), p("Instead of that comes this."), p("And a third one.", { align: "right" })]));
  });

  it("says what was moved, in both places", async () => {
    const [a, b, c] = ["Alpha is the first clause.", "Beta is the second clause.", "Gamma is the third one here."];
    const { xml } = await check(doc([p(a), p(b), p(c), p("End")]), doc([p(b), p(c), p(a), p("End")]));
    const names = [...xml("document").matchAll(/<w:move(From|To)RangeStart [^>]*w:name="([^"]+)"/g)].map((m) => [m[1], m[2]]);
    expect(names).toEqual([["From", "move1_1"], ["To", "move1_1"]]);
  });

  it("goes into headers, footers and notes, and has replaced pictures", async () => {
    const make = (v: number): Document => doc([
      p([run("Text"), run("1", { footnoteRef: "1", verticalAlign: "super" }), run("2", { endnoteRef: "1", verticalAlign: "super" })]),
      image(v === 1 ? "red" : "blue"),
      p("one", { sectionBreak: { type: "nextPage", props: { header: [p(`Part ${v} header`)], footer: [] } } }),
      p("two"),
    ], { section: { ...SECTION, header: [p(`Draft ${v} of the offer`)], footer: [p("Foot"), ...(v === 2 ? [p("More foot")] : [])] }, footnotes: { 1: [p(`Rates of ${2025 + v} apply.`)] }, endnotes: { 1: [p(`See annex ${v}.`)] } });
    const { xml, bytes } = await check(make(1), make(2));
    expect(xml("footnotes")).toMatch(/<w:del .*2026.*<w:ins .*2027/s);
    expect(xml("endnotes")).toContain("<w:ins ");
    const heads = Object.keys(unzipSync(bytes)).filter((f) => /header\d*\.xml$/.test(f)).map((f) => strFromU8(unzipSync(bytes)[f]!)).join("");
    expect(heads.match(/<w:del /g)).toHaveLength(2);
    expect(xml("document")).toMatch(/<w:del [^>]*><w:r>(?:(?!<\/w:del>).)*<w:drawing/s);
    expect(xml("document")).toMatch(/<w:ins [^>]*><w:r>(?:(?!<\/w:ins>).)*<w:drawing/s);
  });

  it("tracks a citation that came, and not the numbers after it", async () => {
    const cite = (id: string, tag: string) => ({ [id]: { id, name: "CITATION", kind: "builtin", instruction: ` CITATION ${tag} \\l 1033 `, spec: { type: "CITATION", items: [{ tag }] } } }) as Document["fields"];
    const source = (tag: string) => ({ [tag]: { tag, type: "book" as const, title: `On ${tag}`, author: [{ family: tag }], year: "2020" } });
    const list: Block = { kind: "custom", id: "list", revision: 0, customType: "wordcanvas:bibliography", data: {} };
    const last = p([run("Second "), run("[1]", { fieldId: "a" }), run(".")]);
    const a = doc([p("First."), last, list, p("End.")], { fields: cite("a", "Ash")!, sources: source("Ash"), citationSettings: { style: "ieee" } });
    const b = doc([p([run("First "), run("[1]", { fieldId: "b" }), run(".")]), last, list, p("End.")], { fields: { ...cite("a", "Ash"), ...cite("b", "Birch") }, sources: { ...source("Ash"), ...source("Birch") }, citationSettings: { style: "ieee" } });
    const { xml } = await check(a, b);
    expect(xml("document").split("Second")[1]).not.toContain("<w:ins ");
    expect(xml("document")).not.toContain("<w:del ");
    expect(xml("document")).toMatch(/<w:ins (?:(?!<\/w:ins>).)*CITATION Birch/s);
  });

  it("says what Word has no tracked change for, and what it took out of content controls", async () => {
    const a = doc([p([run("Name: "), run("Ada", { sdtPath: ["s"] })]), p("x")], { sdts: { s: { type: "plainText", tag: "name" } as never } });
    const b = doc([p([run("Name: "), run("Bob", { sdtPath: ["s"] })]), p("x")], { sdts: a.sdts!, section: { ...SECTION, pageWidthPx: 1056, pageHeightPx: 816 } });
    expect((await check(a, b)).warnings).toEqual(expect.arrayContaining(["compare-untracked", "compare-controls"]));
  });

  it("isn't fooled by a document that only went through a file and back", async () => {
    const a = sampleDoc();
    const b = read((await runExport(a, "docx", (await resolveImages(a)).images)).bytes);
    const pictures = (d: Document): Record<string, string> => Object.fromEntries([...everyBlock(d.blocks)].flatMap((x) => (x.kind === "image" ? [[x.src, "picture"]] : [])));
    const { changes } = compareDocuments({ ...a, blocks: a.blocks.filter((x) => x.kind !== "paragraph" || !x.style.tocEntry) }, b, { imageKeys: { ...pictures(a), ...pictures(b) } });
    // An odd page that a section starts on is a page break there, and a picture with text around it has a place.
    expect(changes.filter((c) => !c.paragraph?.after.pageBreakBefore && c.what !== "objectFormat")).toEqual([]);
  });

  it("holds for anything done to the showcase document", async () => {
    let seed = 11;
    const rnd = (max: number): number => (seed = (seed * 48271) % 2147483647) % max;
    const a = sampleDoc();
    const inContents = new Set(a.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry ? [b.style.tocEntry.targetId] : [])));
    inContents.add(a.bookmarks!["sample"]!.start.blockId); // settle() leaves the bookmark there, for a page reference to find
    const edit = (blocks: Block[], inCell = false): Block[] => blocks.flatMap((b, i): Block[] => {
      if (b.kind === "table") return [{ ...b, rows: b.rows.flatMap((r) => (r.cells.some((c) => (c.rowSpan ?? 1) > 1) || rnd(6) || b.rows.length < 3 ? [{ ...r, cells: r.cells.map((c) => ({ ...c, blocks: edit(c.blocks, true) })) }] : [])) }];
      if (b.kind !== "paragraph" || b.style.tocEntry || b.style.sectionBreak || b.fieldId || b.sdtPath) return [b];
      const what = rnd(inCell ? 25 : 12);
      const text = textOfRuns(b.runs);
      if (what === 0 && !inContents.has(b.id) && i > 0 && !inCell && i < blocks.length - 1) return [];
      if (what === 1) return [b, p(`Added after ${text.slice(0, 20)}`, { align: "right" })];
      if (what === 2 && b.runs.length > 1) return [{ ...b, runs: b.runs.slice(0, -1) }];
      if (what === 3) return [{ ...b, runs: [...b.runs, run(" and a few words", { italic: true })] }];
      if (what === 4) return [{ ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, bold: !r.style.bold } })), style: { ...b.style, spaceAfterPx: 32 } }];
      return [b];
    });
    for (let round = 0; round < 5; round++) {
      const next = edit(a.blocks);
      if (rnd(2)) next.splice(4 + rnd(10), 0, next.splice(20 + rnd(10), 1)[0]!);
      await check(a, { ...a, blocks: next });
    }
  }, 20_000);
});
