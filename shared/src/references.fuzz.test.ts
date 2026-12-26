// Files and other programs can write anything into a field, a list or a bookmark. Whatever
// it is, the document can be read, and that takes no longer than its size allows.
import { describe, expect, it } from "vitest";
import {
  buildTocParagraphs, captionLabels, captionsOf, displayDocument, getListItems, listMarkers, makeDefaultStylesheet, markerText, paragraphsOf, parseFieldInstruction, parseFieldSpec,
  referenceTargets, resolveReferences, textOfRuns, withPageNumbers, type Block, type Document, type FieldSpec, type ListDefinition, type Paragraph, type Run,
} from "./index";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";

type Piece = string | [fieldId: string, stored: string];

const para = (id: string, pieces: Piece[], style: object = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...style },
  runs: pieces.map((p): Run => (typeof p === "string" ? { text: p, style: DEFAULT_CHAR_STYLE } : { text: p[1], style: { ...DEFAULT_CHAR_STYLE, fieldId: p[0] } })),
});
const document = (blocks: Block[], specs: Record<string, unknown> = {}, more: object = {}): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } }, blocks,
  fields: Object.fromEntries(Object.entries(specs).map(([id, spec]) => [id, { id, name: "X", kind: "builtin", instruction: "", spec: spec as FieldSpec }])),
  ...more,
});
const whole = (blockId: string): object => ({ start: { blockId, offset: 0 }, end: { blockId, offset: 1 }, whole: true });
const line = (doc: Document, i: number): string => textOfRuns((resolveReferences(doc).doc.blocks[i] as Paragraph).runs);

/** All that is worked out from a document. */
function readAll(doc: Document): void {
  withPageNumbers(resolveReferences(doc).doc, () => "1");
  captionsOf(doc);
  captionLabels(doc);
  referenceTargets(doc);
  buildTocParagraphs(doc);
  listMarkers(doc);
  getListItems(doc, "l");
}
/** Far more than it takes, and far less than it took. */
function within(ms: number, work: () => void): void {
  const start = performance.now();
  work();
  expect(performance.now() - start).toBeLessThan(ms);
}
const parse = (instruction: string): FieldSpec | undefined => parseFieldSpec(parseFieldInstruction(instruction), DEFAULT_CHAR_STYLE);

describe("a field with a number beyond all bounds", () => {
  it.each([
    { type: "SEQ", label: "Figure", resetLevel: 1e9 }, { type: "SEQ", label: "Figure", start: 1e10, numFmt: "roman" },
    { type: "SEQ", label: "Figure", start: -1 }, { type: "SEQ", label: "Figure", start: 1.5 }, { type: "STYLEREF", level: 1e9 },
  ])("shows the text it has stored: %o", (spec) => {
    within(500, () => expect(line(document([para("a", ["Figure ", ["f", "7"]])], { f: spec }), 0)).toBe("Figure 7"));
  });
  it("isn't worked out when it comes from a Word file either", () => {
    for (const s of ["SEQ Figure \\s 1000000000", "SEQ Figure \\r 100000000000 \\* ROMAN", `SEQ ${"x".repeat(300)}`]) expect(parse(s), s).toBeUndefined();
    expect(parse("SEQ Figure \\r 32767")).toEqual({ type: "SEQ", label: "Figure", start: 32767 });
  });
  it("counts on in digits where letters end", () => {
    const d = document([para("a", [["f", "?"], " ", ["g", "?"]])], { f: { type: "SEQ", label: "F", start: 32767, numFmt: "Roman" }, g: { type: "SEQ", label: "F", numFmt: "Roman" } });
    expect(line(d, 0)).toBe(`${"M".repeat(32)}DCCLXVII 32768`);
  });
});

describe("a list with numbers beyond all bounds", () => {
  const list = (level: object): Record<string, ListDefinition> => ({ l: { id: "l", levels: [{ format: "lowerRoman", text: "%1.", indentLeftPx: 0, hangingPx: 0, start: 1, ...level }] } });
  it.each(["lowerRoman", "upperRoman", "lowerLetter", "upperLetter"] as const)("is written in digits (%s)", (format) => {
    within(500, () => {
      for (const start of [1e11, Infinity, NaN]) markerText(list({ format, start }).l!, 0, [start]);
      expect(markerText(list({ format }).l!, 0, [1e11])).toBe("100000000000.");
    });
  });
  it("counts what is on no level that there can be", () => {
    within(500, () => {
      for (const level of [1e9, 4294967295, -1, NaN, 0.5, "1", undefined]) {
        const d = document([para("a", ["x"], { list: { listId: "l", level } }), para("b", ["y"], { list: { listId: "l", level: 0 } })], {}, { lists: list({}) });
        expect(listMarkers(d).get("b"), String(level)).toMatch(/^i+\.$/);
        readAll(d);
      }
    });
  });
});

describe("references to references", () => {
  /** Paragraphs that each refer `width` times to the next. */
  const chain = (length: number, width: number, last = "end"): Document => {
    const specs: Record<string, FieldSpec> = {};
    const bookmarks: Record<string, object> = {};
    const blocks = Array.from({ length }, (_, i) => {
      bookmarks[`_Ref${i}`] = whole(`p${i}`);
      if (i === length - 1) return para(`p${i}`, [last]);
      return para(`p${i}`, Array.from({ length: width }, (_, k): Piece => {
        specs[`f${i}-${k}`] = { type: "REF", bookmark: `_Ref${i + 1}` };
        return [`f${i}-${k}`, "?"];
      }));
    });
    return document(blocks, specs, { bookmarks });
  };
  it("are followed as far as anybody needs", () => {
    expect(line(chain(20, 1), 0)).toBe("end");
    expect(line(chain(5, 2), 0)).toBe("end".repeat(16));
  });
  it("don't grow without end", () => {
    within(1000, () => {
      const { doc } = resolveReferences(chain(25, 2));
      expect(textOfRuns(doc.blocks.flatMap((b) => (b as Paragraph).runs)).length).toBeLessThan(300_000);
    });
  });
  it("don't run out of stack", () => {
    within(3000, () => expect(line(chain(20_000, 1), 19_998)).toBe("end"));
  });
  it("may go in circles", () => {
    const d = document([para("a", ["a", ["f", "1"]]), para("b", ["b", ["g", "2"]])], { f: { type: "REF", bookmark: "_RefB" }, g: { type: "REF", bookmark: "_RefA" } }, { bookmarks: { _RefA: whole("a"), _RefB: whole("b") } });
    expect(line(d, 0)).toBe("aba");
    readAll(d);
  });
  it("don't repeat a long text for each of them", () => {
    const n = 5000;
    const specs = Object.fromEntries(Array.from({ length: n }, (_, i) => [`f${i}`, { type: "REF", bookmark: "_Ref1" }]));
    const d = document([para("long", ["word ".repeat(3000)]), ...Object.keys(specs).map((id) => para(`p-${id}`, [[id, "?"]]))], specs, { bookmarks: { _Ref1: whole("long") } });
    within(1000, () => expect(JSON.stringify(resolveReferences(d).doc).length).toBeLessThan(3 * JSON.stringify(d).length));
  });
});

describe("the work for a document", () => {
  const many = 20_000;
  const ids = Array.from({ length: many }, (_, i) => `f${i}`);
  const limit = 3000;
  it("grows with its size when all is in one paragraph", () => {
    const specs = Object.fromEntries(ids.map((id, i) => [id, i % 2 ? { type: "REF", bookmark: `_Ref${i}` } : { type: "SEQ", label: "Figure" }]));
    const bookmarks = Object.fromEntries(ids.map((_, i) => [`_Ref${i}`, { start: { blockId: "p", offset: 3 * i }, end: { blockId: "p", offset: 3 * i + 1 } }]));
    const d = document([para("p", ids.flatMap((id): Piece[] => [[id, "?"], ", "]))], specs, { bookmarks });
    within(limit, () => readAll(d));
  });
  it("grows with its size when each caption has its own label, and each paragraph its own style", () => {
    const base = makeDefaultStylesheet();
    const styles = ids.map((id, i) => ({ id, name: id, ...(i > 0 ? { basedOn: ids[i - 1]! } : {}), char: {}, para: {} }));
    const d = document(ids.map((id) => para(`p-${id}`, [[id, "?"]], { namedStyle: id })), Object.fromEntries(ids.map((id) => [id, { type: "SEQ", label: id }])), { stylesheet: { ...base, styles: [...base.styles, ...styles] } });
    within(limit, () => readAll(d));
  });
  it("grows with its size when every entry of a list is the same caption", () => {
    const blocks = [para("c", [["f", "1"], "x".repeat(100_000)]), ...ids.map((id) => para(`e-${id}`, ["?"], { tocEntry: { targetId: "c", level: 1, tocId: "t" } }))];
    const d = document(blocks, { f: { type: "SEQ", label: "Figure" } }, { tocs: { t: { instruction: ' TOC \\c "Figure" ' } } });
    within(limit, () => readAll(d));
  });
});

describe("citations and lists of sources", () => {
  const long = { tag: "A", type: "book", title: "T", year: "2020" };
  const shownIn = (doc: Document): number => paragraphsOf(displayDocument(doc).doc).reduce((n, p) => n + textOfRuns(p.runs).length, 0);
  const citing = (times: number, more: object = {}): Document =>
    document(Array.from({ length: times }, (_, i) => para(`p${i}`, [["f", "?"]])), { f: { type: "CITATION", items: [{ tag: "A", prefix: "x".repeat(4000) }] } }, { sources: { A: long }, ...more });

  it("show no more than the document allows, however often one is there", () => {
    within(3000, () => {
      const [some, more] = [shownIn(citing(2000)), shownIn(citing(4000))];
      expect(some).toBeLessThan(250_000);
      expect(more - some).toBeLessThan(50_000);
      expect(line(citing(4000), 0)).toContain("xxxx");
      expect(line(citing(4000), 3999)).toBe("?");
    });
  });
  it("write out the sources once, and again while there is room", () => {
    const sources = Object.fromEntries(Array.from({ length: 1000 }, (_, i) => [`t${i}`, { ...long, tag: `t${i}`, title: `Title ${i} ${"y".repeat(100)}` }]));
    const lists = (n: number): Block[] => Array.from({ length: n }, (_, i): Block => ({ kind: "custom", id: `l${i}`, revision: 0, customType: "wordcanvas:bibliography", data: { all: true } }));
    within(3000, () => {
      const one = shownIn(document(lists(1), {}, { sources }));
      expect(one).toBeGreaterThan(100_000);
      expect(shownIn(document(lists(2), {}, { sources }))).toBe(2 * one);
      expect(shownIn(document(lists(2000), {}, { sources }))).toBeLessThan(one + 200_000 + 2000 * 50);
    });
  });
});

describe("whatever is in a field", () => {
  let seed = 1;
  const random = (n: number): number => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 8) % n;
  const pick = <T>(from: readonly T[]): T => from[random(from.length)]!;
  const ANYTHING = [undefined, null, NaN, Infinity, -1, 0, 1, 1.5, 1e9, 1e300, true, "", "x", "_Ref1", "p1", "constructor", "__proto__", "x".repeat(400), {}, [], [1]];
  const TYPES = ["SEQ", "STYLEREF", "REF", "NOTEREF", "PAGEREF", "PAGE", "NUMPAGES", "DATE", "IF", "MERGEFIELD", "constructor", "", undefined, null, 5];
  /** An object with some of these keys, and any values or a right one. */
  const anyOf = (right: Record<string, unknown>): Record<string, unknown> =>
    Object.fromEntries(Object.entries(right).filter(() => random(6)).map(([k, v]) => [k, random(2) ? v : pick(ANYTHING)]));
  const spec = (): unknown =>
    random(10) === 0 ? pick(ANYTHING) : { ...anyOf({ label: "Figure", level: 1, bookmark: pick(["_Ref1", "_Ref2"]), numFmt: "roman", resetLevel: 1, start: 3, repeat: true, show: "fullNumber", number: true }), type: pick(TYPES) };

  it("reads the document, and to everybody the same", () => {
    within(10_000, () => {
      for (let round = 0; round < 3000; round++) {
        const specs = Object.fromEntries(["f0", "f1", "f2", "f3"].map((id) => [id, spec()]));
        const place = (): unknown => (random(6) ? anyOf({ blockId: pick(["p0", "p1", "p2"]), offset: random(9) }) : pick(ANYTHING));
        const range = (): unknown => (random(6) ? { ...anyOf({ whole: true }), start: place(), end: place() } : pick(ANYTHING));
        const blocks = [0, 1, 2].map((i) =>
          para(`p${i}`, [pick(["Figure ", ""]), [pick(["f0", "f1", "constructor"]), "1"], ["f2", "2"], " x"], {
            ...(random(2) ? { list: anyOf({ listId: "l", level: 1 }) } : {}), ...(random(2) ? { namedStyle: "Heading1" } : {}),
            ...(random(3) ? {} : { tocEntry: random(6) ? anyOf({ targetId: "p1", level: 1, tocId: "t", number: "1" }) : null }),
          }));
        const doc = document(blocks, specs, {
          stylesheet: makeDefaultStylesheet(), bookmarks: { _Ref1: range(), _Ref2: range() }, tocs: { t: random(4) ? anyOf({ instruction: ' TOC \\a "Figure" ' }) : pick(ANYTHING) },
          lists: { l: anyOf({ id: "l", levels: [0, 1].map(() => anyOf({ format: "decimal", text: "%1.%2", start: 1 })) }) },
        });
        if (random(8) === 0) (doc.fields as Record<string, unknown>).f3 = pick(ANYTHING);
        const what = JSON.stringify([doc.fields, doc.bookmarks, doc.lists, doc.tocs]);
        expect(() => readAll(doc), what).not.toThrow();
        // As it is when it was stored and loaded.
        const loaded = JSON.parse(JSON.stringify(doc)) as Document;
        const again = JSON.parse(JSON.stringify(loaded)) as Document;
        expect(resolveReferences(again).doc, what).toEqual(resolveReferences(loaded).doc);
      }
    });
  }, 15_000);
});
