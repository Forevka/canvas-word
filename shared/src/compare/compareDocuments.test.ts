import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, CharStyle, Document, ImageBlock, Paragraph, ParaStyle, Run, SectionProps, TableBlock } from "../model/document";
import { normalizeRuns } from "../model/ops";
import { buildInstruction } from "../fieldEval";
import type { FieldSpec } from "../model/document";
import { resolveReferences } from "../references";
import { compareDocuments, unnamedImages, type CompareChange, type Comparison } from "./compareDocuments";
import { versionOf } from "./testing";

let n = 0;
const run = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...style } });
const p = (content: string | Run[], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id: `p${n++}`, revision: 0, runs: typeof content === "string" ? [run(content)] : content, style: { ...DEFAULT_PARA_STYLE, ...style } });
const table = (...rows: (string | Block[])[][]): TableBlock => ({ kind: "table", id: `t${n++}`, revision: 0, rows: rows.map((r) => ({ cells: r.map((c) => ({ id: `c${n++}`, blocks: typeof c === "string" ? [p(c)] : c })) })) });
const image = (mediaId: string, widthPx = 100): ImageBlock => ({ kind: "image", id: `i${n++}`, revision: 0, src: "", mediaId, widthPx, heightPx: 80, align: "left" });
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ section: SECTION, blocks, ...more });
const texts = (...lines: string[]): Document => doc(lines.map((l) => p(l)));

/** What there is to read and to see, whatever ids things have. */
const seen = (d: Document): unknown => {
  const list = (blocks: Block[]): unknown[] => blocks.map((b) => {
    if (b.kind === "table") return b.rows.map((r) => r.cells.map((c) => list(c.blocks)));
    if (b.kind !== "paragraph") return b.kind === "image" ? [b.mediaId] : b.kind;
    const { sectionBreak, tocEntry: _toc, ...style } = b.style;
    return {
      runs: normalizeRuns(b.runs.map((r) => {
        const { footnoteRef, endnoteRef, fieldId, sdtPath: _s, ...look } = r.style;
        const note = footnoteRef ? list(d.footnotes![footnoteRef]!) : endnoteRef ? list(d.endnotes![endnoteRef]!) : undefined;
        return { text: note ? JSON.stringify(note) : r.text, style: { ...look, ...(fieldId ? { link: d.fields![fieldId]!.instruction } : {}) } };
      }), DEFAULT_CHAR_STYLE).map((r) => [r.text, r.text && JSON.stringify(Object.entries(r.style).filter(([, v]) => v !== undefined).sort())]),
      style: Object.entries(style).filter(([, v]) => v !== undefined).sort(),
      ...(sectionBreak ? { header: list(sectionBreak.props.header ?? []) } : {}),
    };
  });
  return { blocks: list(d.blocks), header: list(d.section.header ?? []), footer: list(d.section.footer ?? []) };
};
const compare = (a: Document, b: Document): Comparison => {
  const res = compareDocuments(a, b);
  expect(seen(versionOf(res, "before"))).toEqual(seen(a));
  expect(seen(versionOf(res, "after"))).toEqual(seen(b));
  for (const c of res.changes) expect(c.at.blockId).not.toBe("");
  expect(new Set(res.marks.map((m) => m.change)).size).toBe(res.changes.filter((c) => c.kind !== "other").length);
  return res;
};
const say = (c: CompareChange): string => `${c.where === "body" ? "" : `${c.where}: `}${c.kind} ${JSON.stringify(c.before)} ${JSON.stringify(c.after)}`;
const changes = (a: Document, b: Document): string[] => compare(a, b).changes.map(say);

describe("compareDocuments", () => {
  it("finds nothing in two copies of one document", () => {
    expect(changes(texts("One.", "", "Two."), texts("One.", "", "Two."))).toEqual([]);
  });

  it("leaves out what is only for the writer: the goal for the word count, and what isn't spell-checked", () => {
    expect(changes(doc([p("One.")], { wordGoal: 500 }), doc([p("One.")], { wordGoal: 800 }))).toEqual([]);
    const { changes: found } = compareDocuments(doc([p("One.")]), doc([p([run("One.", { noProof: true })])]));
    expect(found).toEqual([]);
  });

  it("says which words and numbers changed", () => {
    expect(changes(texts("The fee is 1,500.00 euro a month."), texts("The fee is 1,750.00 euro a month."))).toEqual(['replace "1,500.00" "1,750.00"']);
    expect(changes(texts("30 days after delivery"), texts("14 days after delivery"))).toEqual(['replace "30" "14"']);
    expect(changes(texts("The old seller pays."), texts("The seller always pays."))).toEqual(['delete "old " ""', 'insert "" "always "']);
    expect(changes(texts("Paid by the seller today"), texts("Paid at our buyer today"))).toEqual(['replace "by the seller" "at our buyer"']);
  });

  it("sees paragraphs that came and went, several in a row as one", () => {
    expect(changes(texts("First clause.", "Last clause."), texts("First clause.", "Something new here.", "And more of it.", "Last clause."))).toEqual(['insert "" "Something new here.\\nAnd more of it."']);
    expect(changes(texts("First clause.", "This one goes away.", "Last clause."), texts("First clause.", "Last clause."))).toEqual(['delete "This one goes away." ""']);
    expect(changes(texts("Only this."), texts("Only this.", "At the end."))).toEqual(['insert "" "At the end."']);
  });

  it("pairs a changed paragraph with what it was, not with what is in its place", () => {
    const [a, b, c] = ["The supplier delivers the goods within thirty days.", "The customer pays every invoice in full.", "Both parties keep this agreement secret."];
    expect(changes(texts(a, b, c), texts("A paragraph that nobody has seen before.", a.replace("thirty", "ten"), c))).toEqual([
      'insert "" "A paragraph that nobody has seen before."', 'replace "thirty" "ten"', `delete "${b}" ""`,
    ]);
  });

  it("sees a paragraph that was divided or joined for what it is", () => {
    const [left, right] = ["The supplier delivers the goods. ", "The customer pays for them within a month."];
    expect(changes(texts(left + right), texts(left, right))).toEqual(['insert "" ""']);
    expect(changes(texts(left, right), texts(left + right))).toEqual(['delete "" ""']);
    expect(changes(texts("Before.", left, right, "After."), texts("Before.", left + right.replace("month", "week"), "After."))).toEqual(['delete "" ""', 'replace "month" "week"']);
  });

  it("follows what was moved", () => {
    const res = compare(texts("Alpha is the first clause.", "Beta is the second clause.", "Gamma is the third one here.", "Delta closes the list."), texts("Beta is the second clause.", "Gamma is the third one here.", "Delta closes the list.", "Alpha is the first clause."));
    expect(res.changes.map(say)).toEqual(['move "Alpha is the first clause." "Alpha is the first clause."']);
    expect(res.doc.blocks.map((b) => b.id).indexOf(res.changes[0]!.from!.blockId)).toBe(0);
    expect(res.doc.blocks.map((b) => b.id).indexOf(res.changes[0]!.at.blockId)).toBe(4);
  });

  it("says what looks different, of text and of paragraphs", () => {
    const res = compare(doc([p([run("make this word stand out")])]), doc([p([run("make "), run("this word", { bold: true }), run(" stand out")])]));
    expect(res.changes).toMatchObject([{ kind: "format", after: "this word", text: { before: { bold: false }, after: { bold: true } } }]);
    // Everything in another font, in text of several looks and in several paragraphs, is one change.
    const look = (fontFamily: string): Document => doc([p([run("plain ", { fontFamily }), run("bold", { fontFamily, bold: true })]), p([run("more", { fontFamily })])]);
    expect(compare(look("Arial"), look("Georgia")).changes).toHaveLength(1);
    expect(compare(doc([p("a heading")]), doc([p([run("a heading", { bold: true })], { align: "center" })])).changes).toMatchObject([{ kind: "format", text: { after: { bold: true } }, paragraph: { before: { align: "left" }, after: { align: "center" } } }]);
  });

  it("doesn't call it a change if the same is said in another way", () => {
    const a = doc([p([run("text", { color: "#000", fontFamily: "Georgia, serif", fontSizePx: 14.6667 })], { spaceAfterPx: 10.6667 })]);
    const b = doc([p([run("text", { color: "#000000", fontFamily: "Georgia", fontSizePx: 14.67, lang: { val: "en-GB" }, letterSpacingPx: 0 })], { spaceAfterPx: 10.67, indentRightPx: 0, keepWithNext: false })]);
    expect(compareDocuments(a, b).changes).toEqual([]);
  });

  it("looks into tables: cells, rows, and a new table where the columns are others", () => {
    const a = doc([p("Prices"), table(["Item", "Price"], ["Chairs", "100"], ["Tables", "250"], ["Lamps", "40"]), p("End")]);
    expect(changes(a, doc([p("Prices"), table(["Item", "Price"], ["Chairs", "120"], ["Lamps", "40"], ["Rugs", "75"]), p("End")]))).toEqual(['replace "100" "120"', 'delete "Tables\\t250" ""', 'insert "" "Rugs\\t75"']);
    expect(changes(a, doc([p("Prices"), table(["Item"], ["Chairs"], ["Tables"], ["Lamps"]), p("End")]))).toHaveLength(1);
    const cell = doc([table([[p("one"), p("two")], "x"])]);
    expect(changes(cell, doc([table([[p("one"), p("extra"), p("two")], "x"])]))).toEqual(['insert "" "extra"']);
  });

  it("looks at tables in tables", () => {
    const nested = (v: string): Document => doc([table(["left", [table(["deep", v]), p("")]]), p("")]);
    expect(changes(nested("one"), nested("two"))).toEqual(['replace "one" "two"']);
  });

  it("sees a picture that was replaced, and one that only got another size", () => {
    expect(changes(doc([p("a"), image("x"), p("b")]), doc([p("a"), image("y"), p("b")]))).toEqual(['replace "" ""']);
    expect(compare(doc([image("x"), p("b")]), doc([image("x", 200), p("b")])).changes).toMatchObject([{ kind: "other", what: "objectFormat" }]);
    const local = (src: string): Document => doc([{ ...image(""), mediaId: undefined, src } as never, p("b")]);
    expect(compareDocuments(local("blob:1"), local("blob:2"), { imageKeys: { "blob:1": "same", "blob:2": "same" } }).changes).toEqual([]);
    expect(compareDocuments(local("blob:1"), local("blob:2")).changes).toHaveLength(1);
  });

  it("compares headers, footers, and those of every section", () => {
    const make = (head: string, mid: string): Document => doc([p("one", { sectionBreak: { type: "nextPage", props: { header: [p(mid)] } } }), p("two")], { section: { ...SECTION, header: [p(head)], footer: [p("Page")] } });
    expect(changes(make("Draft 1", "Part A"), make("Draft 2", "Part B"))).toEqual(['header: replace "1" "2"', 'header: replace "A" "B"']);
    const none = doc([p("text")]);
    expect(changes(none, doc([p("text")], { section: { ...SECTION, footer: [p("New footer")] } }))).toEqual(['footer: insert "" "New footer"']);
  });

  it("compares notes with what they were, not with what has their number now", () => {
    const ref = (id: string, no: string): Run => run(no, { footnoteRef: id, verticalAlign: "super" });
    const a = doc([p([run("Alpha"), ref("1", "1"), run(" and beta"), ref("2", "2")])], { footnotes: { 1: [p("See the first annex.")], 2: [p("Rates of last year apply.")] } });
    const b = doc([p([run("Alpha"), ref("1", "1"), run(" new"), ref("2", "2"), run(" and beta"), ref("3", "3")])], { footnotes: { 1: [p("See the first annex.")], 2: [p("A note in between.")], 3: [p("Rates of this year apply.")] } });
    const res = compare(a, b);
    expect(res.changes.map(say)).toEqual(['insert "" "new2 "', 'footnote: replace "last" "this"']);
    expect(Object.keys(res.doc.footnotes!)).toHaveLength(3);
  });

  it("doesn't call the space a change that follows the number in a note from a file", () => {
    const make = (id: string, text: string | Run[]): Document => doc([p([run("Alpha"), run("1", { footnoteRef: id })])], { footnotes: { [id]: [p(text)] } });
    const [own, file] = [make("fn_a", [run("See annex A.", { bold: true })]), make("fn2", [run(" "), run("See annex A.", { bold: true })])];
    expect(compareDocuments(own, file).changes).toEqual([]);
    expect(compareDocuments(file, own).changes).toEqual([]);
    expect(compareDocuments(own, make("fn2", " See annex B.")).changes.map(say)).toContain('footnote: replace "A" "B"');
    expect(compareDocuments(make("fn2", "See annex A."), make("fn3", " See annex A.")).changes).toHaveLength(1);
    expect(own.footnotes!["fn_a"]![0]!.runs[0]!.text).toBe("See annex A.");
  });

  it("keeps a list one list, and says if a paragraph left it", () => {
    const list = { id: "l", levels: [{ format: "decimal" as const, text: "%1.", indentLeftPx: 24, hangingPx: 22, start: 1 }] };
    const item = (t: string): Paragraph => p(t, { list: { listId: "l", level: 0 } });
    const res = compare(doc([item("one thing"), item("another thing"), item("the last thing")], { lists: { l: list } }), doc([item("one thing"), item("something else in between here"), item("another thing"), p("the last thing")], { lists: { l: { ...list, id: "l" } } }));
    expect(res.changes.map((c) => c.kind)).toEqual(["insert", "format"]);
    expect(res.doc.blocks.map((b) => (b as Paragraph).style.list?.listId)).toEqual(["l", "l", "l", undefined]);
    expect(Object.keys(res.doc.lists!)).toEqual(["l"]);
  });

  it("doesn't call page numbers and dates changes, and brings the contents up to date without a word", () => {
    const field = (text: string): Document => doc([p([run("Printed on "), run(text, { fieldId: "f" })])], { fields: { f: { id: "f", instruction: ' DATE \\@ "d.M.yyyy" ', name: "DATE", kind: "builtin" } } });
    expect(compareDocuments(field("1.2.2026"), field("9.3.2026")).changes).toEqual([]);
    const toc = (page: string): Document => {
      const h = p("Scope of work");
      return doc([p(`Scope of work\t${page}`, { tocEntry: { targetId: h.id, level: 0 } }), p("Introduction"), h]);
    };
    const res = compareDocuments(toc("2"), toc("7"));
    expect(res.changes).toEqual([]);
    expect((res.doc.blocks[0] as Paragraph).style.tocEntry!.targetId).toBe(res.doc.blocks[2]!.id);
  });

  it("takes bookmarks along to where their text is", () => {
    const target = p("The supplier delivers the goods.");
    const b = doc([p("Entirely new opening words."), target], { bookmarks: { goods: { start: { blockId: target.id, offset: 26 }, end: { blockId: target.id, offset: 31 } } } });
    const res = compare(texts("The old supplier delivers the goods."), b);
    const { start, end } = res.doc.bookmarks!.goods!;
    const text = (res.doc.blocks.find((x) => x.id === start.blockId) as Paragraph).runs.map((r) => r.text).join("");
    expect(text.slice(start.offset, end.offset)).toBe("goods");
  });

  it("leaves both documents as they were, and can compare one with itself", () => {
    const a = doc([p("one two"), table(["x", "y"]), p("end")], { section: { ...SECTION, header: [p("head")] } });
    const b = structuredClone(a);
    (b.blocks[0] as Paragraph).runs[0]!.text = "one three";
    const [was, is] = [structuredClone(a), structuredClone(b)];
    const res = compare(a, b);
    expect([a, b]).toEqual([was, is]);
    const ids = res.doc.blocks.map((x) => x.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(compareDocuments(a, a).changes).toEqual([]);
  });

  // Whatever people do to a document, both versions can be had back exactly.
  it("loses nothing, whatever was done", () => {
    let seed = 7;
    const rnd = (max: number): number => (seed = (seed * 48271) % 2147483647) % max;
    const WORDS = "the of agreement supplier customer shall pay deliver goods within 30 14 days invoice € term, party. liability (a) – notice".split(" ");
    const words = (k: number): string => Array.from({ length: k }, () => WORDS[rnd(WORDS.length)]).join(" ");
    const styled = (text: string): Run[] => (rnd(3) ? [run(text)] : [run(text.slice(0, 5)), run(text.slice(5), { bold: true })]);
    const block = (): Block => (rnd(6) ? p(styled(words(rnd(14))), rnd(4) ? {} : { align: "center" }) : table(...Array.from({ length: 1 + rnd(3) }, () => [words(2), words(1), words(3)])));
    const edit = (blocks: Block[]): Block[] => blocks.flatMap((b): Block[] => {
      const what = rnd(14);
      if (what === 0) return [];
      if (what === 1) return [b, block()];
      if (b.kind === "table") {
        const rows = b.rows.flatMap((r) => (rnd(5) === 0 ? [] : [{ cells: r.cells.map((c) => ({ ...c, blocks: rnd(4) ? c.blocks : edit(c.blocks) })) }]));
        for (const r of rows) for (const c of r.cells) if (c.blocks.at(-1)?.kind !== "paragraph") c.blocks = [...c.blocks, p("")];
        return rows.length ? [{ ...b, rows }] : [];
      }
      if (b.kind !== "paragraph") return [b];
      const text = b.runs.map((r) => r.text).join("");
      const at = rnd(text.length + 1);
      if (what === 2) return [p(text.slice(0, at)), p(text.slice(at))];
      if (what === 3) return [p(styled(text.slice(0, at) + words(2) + text.slice(at)), b.style)];
      if (what === 4) return [p(styled(text.slice(0, at)), b.style)];
      if (what === 5) return [{ ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, italic: true } })) }];
      return [b];
    });
    for (let round = 0; round < 300; round++) {
      const a = doc([...Array.from({ length: rnd(9) }, block), p(words(3))], { section: { ...SECTION, header: [p(words(3))] } });
      const next = edit(a.blocks);
      if (rnd(3) === 0 && next.length > 2) next.splice(rnd(next.length), 0, next.splice(rnd(next.length), 1)[0]!);
      compare(a, doc([...next, p(words(rnd(3)))], { section: { ...SECTION, header: edit(a.section.header!) } }));
    }
  });

  describe("with captions", () => {
    /** `[Figure]` is the number of a caption, `[>name]` a reference to that caption. Every
     *  number says 1 until it is worked out. */
    const captioned = (...lines: string[]): Document => {
      const d = doc([], { fields: {}, bookmarks: {} });
      for (const line of lines) {
        const block = p(line.split(/(\[[^\]]*\])/).filter(Boolean).map((t) => {
          const [, to, name] = /^\[(>?)(.*)\]$/.exec(t) ?? [];
          if (name === undefined) return run(t);
          const spec: FieldSpec = to ? { type: "REF", bookmark: `_Ref${name}` } : { type: "SEQ", label: name };
          const id = `f${Object.keys(d.fields!).length}`;
          d.fields![id] = { id, name: spec.type, kind: "builtin", instruction: buildInstruction(spec), spec };
          return run("1", { fieldId: id });
        }));
        const name = /^Figure .*: (\w+)/.exec(line)?.[1];
        if (name) d.bookmarks![`_Ref${name}`] = { start: { blockId: block.id, offset: 0 }, end: { blockId: block.id, offset: 0 }, whole: true };
        d.blocks.push(block);
      }
      return d;
    };
    const reads = (d: Document): string[] => resolveReferences(d).doc.blocks.map((b) => (b as Paragraph).runs.map((r) => r.text).join(""));

    it("sees the caption that came, not the numbers that followed from it", () => {
      const a = captioned("See [>Sales] and [>Costs].", "Figure [Figure]: Sales", "Figure [Figure]: Costs");
      const b = captioned("See [>Sales] and [>Costs].", "Figure [Figure]: Profit", "Figure [Figure]: Sales", "Figure [Figure]: Costs");
      const res = compareDocuments(a, b);
      expect(res.changes.map(say)).toEqual(['insert "" "Figure 1: Profit"']);
      expect(reads(res.doc)).toEqual(["See Figure 2: Sales and Figure 3: Costs.", "Figure 1: Profit", "Figure 2: Sales", "Figure 3: Costs"]);
      expect(compareDocuments(b, a).changes.map(say)).toEqual(['delete "Figure 1: Profit" ""']);
    });

    it("shows each caption with the number it has in its own version", () => {
      const a = captioned("Figure [Figure]: Sales in March", "Between.", "See [>Sales].");
      const b = captioned("Between.", "See [>Sales].", "Figure [Figure]: Sales in May", "Figure [Figure]: Costs");
      const { doc: all, changes } = compareDocuments(a, b);
      expect(changes.map(say)).toEqual(['delete "Figure 1: Sales in March" ""', 'insert "" "Figure 1: Sales in May\\nFigure 2: Costs"']);
      expect(reads(all)).toEqual(["Figure 1: Sales in March", "Between.", "See Figure 1: Sales in May.", "Figure 1: Sales in May", "Figure 2: Costs"]);
      // They are still fields, which refer to a bookmark that is there.
      const names = Object.values(all.fields!).filter((f) => f.name === "REF").map((f) => f.instruction.split(" ")[2]!);
      expect(names.every((name) => all.bookmarks![name]?.whole)).toBe(true);
    });
  });

  it("leaves the chapter's name in a header to each page", () => {
    const named = (word: string): Document => {
      const spec: FieldSpec = { type: "STYLEREF", level: 1 };
      const field = (id: string) => ({ [id]: { id, name: "STYLEREF", kind: "builtin" as const, instruction: buildInstruction(spec), spec } });
      return doc([p("One", { namedStyle: "Heading1" }), p([run(`${word} `), run("One", { fieldId: "text" })])], { fields: { ...field("head"), ...field("text") }, section: { ...SECTION, header: [p([run("One", { fieldId: "head" })])] } });
    };
    const { doc: all } = compareDocuments(named("old"), named("new"));
    const specOf = (b: Block | undefined): unknown => all.fields![(b as Paragraph).runs.find((r) => r.style.fieldId)!.style.fieldId!]!.spec;
    expect(specOf(all.section.header![0])).toEqual({ type: "STYLEREF", level: 1 });
    expect(specOf(all.blocks[1])).toBeUndefined();
  });

  it("takes little time for a long document", () => {
    const line = (i: number, x = ""): string => `Clause ${i}. The supplier shall deliver item ${i * 7} to the customer within ${i % 60} days${x} of the order, and the customer shall pay for it.`;
    const lines = Array.from({ length: 6000 }, (_, i) => line(i));
    const next = lines.flatMap((l, i) => (i % 97 === 0 ? [] : i % 53 === 0 ? [l, `An added remark about number ${i}.`] : i % 11 === 0 ? [line(i, " (working days)")] : [l]));
    const [a, b] = [texts(...lines), texts(...next)];
    const start = performance.now();
    expect(compareDocuments(a, b).changes.length).toBeGreaterThan(500);
    expect(performance.now() - start).toBeLessThan(4000);
  });

  it("takes the new version's watermark, and says that it is another", () => {
    const text = (t: string) => ({ kind: "text" as const, text: t, fontFamily: "Arial", color: "#c0c0c0" });
    const picture = (src: string) => ({ kind: "picture" as const, src, widthPx: 100, heightPx: 80 });
    const what = (a: Document["watermark"], b: Document["watermark"], imageKeys = {}): unknown[] => {
      const res = compareDocuments(doc([p("One.")], a ? { watermark: a } : {}), doc([p("One.")], b ? { watermark: b } : {}), { imageKeys });
      expect(res.doc.watermark).toEqual(b);
      return res.changes.map((c) => c.what);
    };
    expect(what(text("DRAFT"), text("DRAFT"))).toEqual([]);
    expect(what(text("DRAFT"), text("FINAL"))).toEqual(["watermark"]);
    expect(what(text("DRAFT"), undefined)).toEqual(["watermark"]);
    expect(what(undefined, picture("blob:1"))).toEqual(["watermark"]);
    // The same picture has another address in each document.
    expect(what(picture("blob:1"), picture("blob:2"), { "blob:1": "k", "blob:2": "k" })).toEqual([]);
    expect([...unnamedImages(doc([], { watermark: picture("blob:1") }))]).toHaveLength(1);
  });

  it("keeps sections that begin on the same page, and says when one begins elsewhere now", () => {
    const columns = { count: 2, gapPx: 48 };
    const two = (type: "continuous" | "nextPage", word: string): Document =>
      doc([p("Title", { sectionBreak: { type: "nextPage", props: {} } }), p(`Some ${word} text.`, { sectionBreak: { type, props: { columns } } }), p("Below.")], { section: { ...SECTION, breakType: "continuous" } });
    const res = compare(two("continuous", "old"), two("continuous", "new"));
    expect(res.changes.map(say)).toEqual(['replace "old" "new"']);
    expect(res.doc.section.breakType).toBe("continuous");
    expect(res.doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? [b.style.sectionBreak] : []))).toEqual([{ type: "nextPage", props: {} }, { type: "continuous", props: { columns } }]);
    expect(compare(two("continuous", "old"), two("nextPage", "old")).changes.map((c) => c.what)).toEqual(["pageSetup"]);
  });
});
