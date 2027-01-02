import { describe, expect, it } from "vitest";
import {
  applyEdit, applyOps, restoreBookmarks, bodyParagraphs, buildCaptionList, buildInstruction, buildTocInstruction, buildTocParagraphs, captionLabels, captionsOf,
  headingListDefinition, headingNumberingOf, makeDefaultStylesheet, mergeDocuments, MISSING_REFERENCE, modelRange, NO_CAPTIONS,
  parseFieldInstruction, parseFieldSpec, parseTocInstruction, referenceTargets, resolveReferences, textOfRuns, toModelOffset, toShownOffset,
  transformOp, withPageNumbers, type Block, type BookmarkRange, type Document, type FieldSpec, type Op, type Paragraph, type Run, type TableBlock,
} from "./index";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";

type Piece = string | [id: string, spec: FieldSpec, stored?: string];

/** A document of paragraphs given as text and fields. */
class Doc {
  doc: Document = {
    section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } },
    blocks: [], fields: {}, stylesheet: makeDefaultStylesheet(),
  };
  para(id: string, pieces: Piece[], style: Partial<Paragraph["style"]> = {}): Paragraph {
    const runs: Run[] = pieces.map((piece) => {
      if (typeof piece === "string") return { text: piece, style: { ...DEFAULT_CHAR_STYLE } };
      const [fieldId, spec, stored] = piece;
      this.doc.fields![fieldId] = { id: fieldId, name: spec.type, kind: "builtin", instruction: buildInstruction(spec), spec };
      return { text: stored ?? "1", style: { ...DEFAULT_CHAR_STYLE, fieldId } };
    });
    return { kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE, ...style } };
  }
  add(id: string, pieces: Piece[], style: Partial<Paragraph["style"]> = {}): this {
    this.doc.blocks.push(this.para(id, pieces, style));
    return this;
  }
  figure(id: string, text = `: ${id}`): this {
    return this.add(id, ["Figure ", [`n-${id}`, { type: "SEQ", label: "Figure" }], text]);
  }
  heading(id: string, level: number, text = id): this {
    return this.add(id, [text], { namedStyle: `Heading${level}`, list: { listId: "h", level: level - 1 } });
  }
  bookmark(name: string, blockId: string, start: number, end: number): this {
    (this.doc.bookmarks ??= {})[name] = { start: { blockId, offset: start }, end: { blockId, offset: end } };
    return this;
  }
  whole(name: string, blockId: string): this {
    const end = textOfRuns(bodyParagraphs(this.doc).find((p) => p.id === blockId)!.runs).length;
    (this.doc.bookmarks ??= {})[name] = { start: { blockId, offset: 0 }, end: { blockId, offset: end }, whole: true };
    return this;
  }
}

const reads = (doc: Document): string[] => bodyParagraphs(resolveReferences(doc).doc).map((p) => textOfRuns(p.runs));
const ref = (bookmark: string, show?: Extract<FieldSpec, { type: "REF" }>["show"]): FieldSpec => ({ type: "REF", bookmark, ...(show ? { show } : {}) });

/** "Chapter 1." and "a)" */
const headingNumbers = (): NonNullable<Document["lists"]> => ({
  h: { id: "h", levels: (["Chapter %1.", "%2)"] as const).map((text, i) => ({ format: i ? "lowerLetter" : "decimal", text, start: 1, indentLeftPx: 0, hangingPx: 0 })) },
});

describe("what a header says of its page", () => {
  const thesis = (): Doc => {
    const d = new Doc().add("front", ["front"]).heading("One", 1).add("end", ["end"]).heading("Two", 1).add("z", ["z"]);
    d.doc.section.header = [d.para("head", ["In ", ["f", { type: "STYLEREF", level: 1 }]])];
    d.doc.section.footer = [d.para("foot", ["no field"])];
    return d;
  };
  const says = (doc: Document, k: number): Block[] => {
    const { doc: shown, pages } = resolveReferences(doc);
    return pages!.read(shown.section.header!, () => k).blocks;
  };

  it("is that of the first page of its section until the pages are known", () => {
    const { doc } = thesis();
    const own = thesis().para("own", ["", ["g", { type: "STYLEREF", level: 1, last: true }]]);
    doc.fields!.g = { id: "g", name: "STYLEREF", kind: "builtin", instruction: " STYLEREF 1 ", spec: { type: "STYLEREF", level: 1 } };
    const end = doc.blocks[2] as Paragraph;
    doc.blocks[2] = { ...end, style: { ...end.style, sectionBreak: { type: "nextPage", props: { header: [own] } } } };
    const shown = resolveReferences(doc).doc;
    const [first] = (shown.blocks[2] as Paragraph).style.sectionBreak!.props.header!;
    expect(textOfRuns((first as Paragraph).runs)).toBe("One");
    expect(textOfRuns((shown.section.header![0] as Paragraph).runs)).toBe("In Two");
    expect(doc.blocks[2]).toMatchObject({ style: { sectionBreak: { props: { header: [own] } } } });
  });

  it("is the same array for the same text, so that a key pressed in the text lays out no header", () => {
    const { doc } = thesis();
    const typed = applyOps(doc, [{ type: "insertText", at: { blockId: "z", offset: 1 }, text: "z" }]);
    for (const k of [0, 1]) expect(says(typed, k)).toBe(says(doc, k));
    expect(says(doc, 0)).not.toBe(says(doc, 1));
    expect(resolveReferences(typed).doc.section.header).toBe(resolveReferences(doc).doc.section.header);
    const renamed = applyOps(doc, [{ type: "insertText", at: { blockId: "Two", offset: 3 }, text: "!" }]);
    expect(says(renamed, 0)).toBe(says(doc, 0));
    expect(textOfRuns((says(renamed, 1)[0] as Paragraph).runs)).toBe("In Two!");
    // No field in it: as it is in the document.
    expect(resolveReferences(doc).pages!.read(doc.section.footer!, () => 0).blocks).toBe(doc.section.footer);
  });

  it("is written as Word has it, and read again the same", () => {
    const parse = (s: string): FieldSpec | undefined => parseFieldSpec(parseFieldInstruction(s), DEFAULT_CHAR_STYLE);
    for (const spec of [
      { type: "STYLEREF", level: 1 }, { type: "STYLEREF", level: 1, last: true }, { type: "STYLEREF", level: 2, show: "number" }, { type: "STYLEREF", level: 2, show: "fullNumber", last: true },
      { type: "STYLEREF", level: 2, show: "relativeNumber" }, { type: "STYLEREF", level: 1, show: "position" }, { type: "STYLEREF", level: 0, style: "Part Title" }, { type: "STYLEREF", level: 0, style: "Titre 1", number: true },
    ] satisfies FieldSpec[]) expect(parse(buildInstruction(spec)), buildInstruction(spec)).toEqual(spec);
    expect(buildInstruction({ type: "STYLEREF", level: 1 })).toBe(" STYLEREF 1 ");
    expect(parse(" STYLEREF  1 \\n \\l \\* MERGEFORMAT ")).toEqual({ type: "STYLEREF", level: 1, show: "number", last: true });
  });

  it("says above or below in the text, and numbers as Word has them", () => {
    const d = new Doc();
    d.doc.lists = headingNumbers();
    d.add("a", [["p1", { type: "STYLEREF", level: 1, show: "position" }]]).heading("One", 1).heading("Sub", 2);
    d.add("b", [["p2", { type: "STYLEREF", level: 1, show: "position" }], " ", ["n", { type: "STYLEREF", level: 2, show: "number" }], " ", ["w", { type: "STYLEREF", level: 2, show: "fullNumber" }]]);
    expect(reads(d.doc)).toEqual(["below", "One", "Sub", "above a) Chapter 1.a)"]);
  });

  it("says it in Ukrainian where the document is", () => {
    const d = new Doc();
    d.doc.lists = headingNumbers();
    d.add("a", ["Її описано ", ["p1", { type: "STYLEREF", level: 1, show: "position" }]]).heading("Історія міста", 1);
    d.add("b", ["Як сказано ", ["p2", { type: "STYLEREF", level: 1, show: "position" }], ", ", ["gone", { type: "REF", bookmark: "nowhere" }]]);
    expect(reads(d.doc)).toEqual(["Її описано нижче", "Історія міста", "Як сказано вище, [посилання не знайдено]"]);
    expect(buildCaptionList(d.doc, "l", ' TOC \\h \\c "Рисунок" ').map((p) => textOfRuns(p.runs))).toEqual(["Підписів не знайдено."]);
  });
});

describe("caption numbers", () => {
  it("count in reading order, each label for itself, through tables and text boxes", () => {
    const d = new Doc().figure("a").add("t1", ["Table ", ["nt", { type: "SEQ", label: "Table" }]]);
    const inCell = d.para("b", ["Figure ", ["n-b", { type: "SEQ", label: "figure" }]]);
    d.doc.blocks.push({ kind: "table", id: "t", revision: 3, rows: [{ cells: [{ id: "c", blocks: [inCell] }] }] } as unknown as TableBlock);
    d.doc.blocks.push({ kind: "shape", id: "s", revision: 0, text: { blocks: [d.para("c", ["Figure ", ["n-c", { type: "SEQ", label: "Figure", numFmt: "Roman" }]])] } } as unknown as Block);
    d.figure("d");
    expect(reads(d.doc)).toEqual(["Figure 1: a", "Table 1", "Figure 2", "Figure III", "Figure 4: d"]);
    // What changed inside gives its table another revision, or its cached layout would stay.
    expect(resolveReferences(d.doc).doc.blocks[2]!.revision).not.toBe(3);
    expect(d.doc.blocks[2]!.revision).toBe(3);
  });

  it("follow inserting, deleting and moving, with no edit to the captions after it", () => {
    const d = new Doc().figure("a").figure("b").figure("c");
    const first = d.doc.blocks[0]!;
    const extra = d.para("x", ["Figure ", ["n-x", { type: "SEQ", label: "Figure" }], ": x"]);
    const inserted = applyOps(d.doc, [{ type: "insertBlock", index: 1, block: extra }]);
    expect(reads(inserted)).toEqual(["Figure 1: a", "Figure 2: x", "Figure 3: b", "Figure 4: c"]);
    expect(reads(applyOps(d.doc, [{ type: "removeBlock", blockId: "a" }]))).toEqual(["Figure 1: b", "Figure 2: c"]);
    expect(reads(applyOps(d.doc, [{ type: "removeBlock", blockId: "a" }, { type: "insertBlock", index: 2, block: first }]))).toEqual(["Figure 1: b", "Figure 2: c", "Figure 3: a"]);
  });

  it("start again with each chapter, and show its number", () => {
    const d = new Doc();
    const caption = (id: string): void => void d.add(id, [
      "Figure ", [`c-${id}`, { type: "STYLEREF", level: 1, number: true }], "-", [`n-${id}`, { type: "SEQ", label: "Figure", resetLevel: 1 }],
    ]);
    d.heading("One", 1); caption("a"); caption("b"); d.heading("sub", 2); caption("c"); d.heading("Two", 1); caption("d");
    d.doc.lists = { h: headingListDefinition(d.doc, "chapter") };
    expect(reads(d.doc)).toEqual(["One", "Figure 1-1", "Figure 1-2", "sub", "Figure 1-3", "Two", "Figure 2-1"]);
    expect(captionsOf(d.doc).map((c) => [c.numberStart, c.numberEnd])).toEqual([[7, 10], [7, 10], [7, 10], [7, 10]]);
  });

  it("obey the switches of a Word field", () => {
    const seq = (id: string, more: Partial<Extract<FieldSpec, { type: "SEQ" }>>): Piece => [id, { type: "SEQ", label: "Figure", ...more }];
    const d = new Doc().add("p", [seq("a", {}), " ", seq("b", { repeat: true }), " ", seq("c", { start: 7 }), " ", seq("d", {})]);
    expect(reads(d.doc)).toEqual(["1 1 7 8"]);
  });

  it("leaves a document without any alone", () => {
    const d = new Doc().add("p", ["text"]);
    expect(resolveReferences(d.doc).doc).toBe(d.doc);
    const right = new Doc().figure("a");
    expect(resolveReferences(right.doc).doc).toBe(right.doc);
  });

  it("gives equal documents equal revisions, and different numbers different ones", () => {
    const make = (n: number): Document => {
      const d = new Doc();
      for (let i = 0; i <= n; i++) d.figure(i === n ? "last" : `f${i}`);
      return d.doc;
    };
    const last = (n: number): number => resolveReferences(make(n)).doc.blocks[n]!.revision;
    expect(last(1)).toBe(last(1));
    expect(new Set([1, 2, 3, 4].map(last)).size).toBe(4);
  });
});

describe("cross-references", () => {
  const sample = (): Doc => {
    const d = new Doc()
      .heading("intro", 1, "Introduction")
      .add("see", [
        "See ", ["r1", ref("_Ref1")], ", ", ["r2", ref("_Ref2")], ", ", ["r3", ref("_Ref3")], ", section ", ["r4", ref("_Ref4", "relativeNumber")],
        " ", ["r5", ref("_Ref4")], " ", ["r6", ref("_Ref4", "position")], ", ", ["r7", ref("_Ref5", "position")],
      ])
      .figure("a", ": A bridge").figure("b", ": A tower").heading("m", 2, "Method");
    d.doc.lists = { h: headingListDefinition(d.doc, "decimal") };
    return d.bookmark("_Ref1", "b", 0, 8).bookmark("_Ref2", "b", 7, 8).whole("_Ref3", "b").whole("_Ref4", "m").whole("_Ref5", "intro");
  };
  const line = (doc: Document): string => reads(doc)[1]!;

  it("show label and number, number, whole caption, heading number and text, above or below", () => {
    expect(line(sample().doc)).toBe("See Figure 2, 2, Figure 2: A tower, section 1.1 Method below, above");
  });

  it("follow their target's number and text", () => {
    const doc = applyOps(sample().doc, [
      { type: "removeBlock", blockId: "a" },
      { type: "insertText", at: { blockId: "b", offset: 8 }, text: " (old)", style: DEFAULT_CHAR_STYLE }, // right after the number
      { type: "insertText", at: { blockId: "m", offset: 6 }, text: "s" }, // at the very end
      { type: "insertText", at: { blockId: "m", offset: 0 }, text: "Our " }, // and at the start
    ]);
    expect(line(doc)).toBe("See Figure 1, 1, Figure 1 (old): A tower, section 1.1 Our Methods below, above");
  });

  it("stay on a heading that is split or merged", () => {
    const split = applyOps(sample().doc, [{ type: "splitParagraph", at: { blockId: "m", offset: 6 }, newBlockId: "m2" }]);
    expect(line(split)).toContain("section 1.1 Method below");
    const pushed = applyOps(sample().doc, [{ type: "splitParagraph", at: { blockId: "m", offset: 0 }, newBlockId: "m2" }]);
    expect(line(pushed)).toContain("Method below");
  });

  it("say so when the target is gone, and find it again when it is moved or put back", () => {
    const { doc } = sample();
    const b = doc.blocks[3]!;
    const gone = applyOps(doc, [{ type: "removeBlock", blockId: "b" }]);
    const none = MISSING_REFERENCE;
    expect(line(gone)).toBe(`See ${none}, ${none}, ${none}, section 1.1 Method below, above`);
    expect(line(applyOps(gone, [{ type: "insertBlock", index: 2, block: b }]))).toBe("See Figure 1, 1, Figure 1: A tower, section 1.1 Method below, above");
  });

  it("show the text when a heading isn't numbered any more", () => {
    const { doc } = sample();
    expect(line({ ...doc, lists: {} })).toContain("section Method Method below");
  });

  it("don't go round in circles", () => {
    const d = new Doc().add("p", ["x ", ["r", ref("_Ref1")]]).whole("_Ref1", "p");
    expect(reads(d.doc)).toEqual(["x x"]);
  });

  it("show a note's number", () => {
    const d = new Doc().add("p", ["text", "2"]).add("q", [["r", { type: "NOTEREF", bookmark: "_Ref1" }, "9"]]).bookmark("_Ref1", "p", 4, 5);
    (d.doc.blocks[0] as Paragraph).runs[1]!.style.footnoteRef = "fn";
    d.doc.footnotes = { fn: [d.para("n", ["note"])] };
    expect(reads(d.doc)[1]).toBe("2");
    expect(referenceTargets(d.doc)).toEqual([{ kind: "footnote", text: "note", number: "2", blockId: "p", start: 4, end: 5 }]);
  });

  it("list what can be pointed at", () => {
    const d = sample().bookmark("mine", "a", 0, 3);
    expect(referenceTargets(d.doc).map((t) => [t.kind, t.number, t.text])).toEqual([
      ["heading", "1", "Introduction"], ["caption", undefined, "Figure 1: A bridge"], ["caption", undefined, "Figure 2: A tower"],
      ["heading", "1.1", "Method"], ["bookmark", undefined, "mine"],
    ]);
  });

  it("are as before when a deletion is undone", () => {
    const { doc } = sample();
    for (const op of [
      { type: "deleteRange", blockId: "b", start: 0, end: 17 }, { type: "deleteRange", blockId: "b", start: 3, end: 8 },
      { type: "mergeParagraphs", firstBlockId: "a" }, { type: "removeBlock", blockId: "b" },
    ] as Op[]) {
      const res = applyEdit(doc, op);
      expect(applyOps(res.doc, [res.inverse, ...restoreBookmarks(doc, res)]).bookmarks, JSON.stringify(op)).toEqual(doc.bookmarks);
    }
  });

  it("are read from Word's fields and written back the same", () => {
    const parse = (s: string): FieldSpec | undefined => parseFieldSpec(parseFieldInstruction(s), DEFAULT_CHAR_STYLE);
    const specs: FieldSpec[] = [
      { type: "SEQ", label: "Figure" }, { type: "SEQ", label: "Table", numFmt: "Roman", resetLevel: 1 }, { type: "SEQ", label: "X", start: 3 }, { type: "SEQ", label: "X", repeat: true },
      { type: "STYLEREF", level: 1, number: true }, { type: "STYLEREF", level: 2 }, ref("_Ref1"), ref("_Ref1", "number"), ref("_Ref1", "fullNumber"),
      ref("_Ref1", "relativeNumber"), ref("_Ref1", "position"), { type: "NOTEREF", bookmark: "_Ref1" }, { type: "NOTEREF", bookmark: "_Ref1", superscript: true },
    ];
    for (const spec of specs) expect(parse(buildInstruction(spec)), buildInstruction(spec)).toEqual(spec);
    expect(buildInstruction(specs[0]!)).toBe(" SEQ Figure \\* ARABIC ");
    expect(buildInstruction({ type: "SEQ", label: "Figure", resetLevel: 1 })).toBe(" SEQ Figure \\* ARABIC \\s 1 ");
    // What we would get wrong stays what Word made of it.
    for (const s of ["REF _Ref1 \\r \\p \\h", "SEQ Figure \\h", "SEQ Figure \\* CardText", "SEQ Figure other", "STYLEREF 1 \\n \\t", "STYLEREF 1 \\n \\w", "STYLEREF \\l", "REF _Ref1 \\* Upper"]) expect(parse(s), s).toBeUndefined();
    expect(parse("REF _Ref1 \\h  \\* MERGEFORMAT ")).toEqual(ref("_Ref1"));
  });
});

it("keeps bookmarks where they are when page numbers are filled in", () => {
  const d = new Doc().add("a", ["On page ", ["f", { type: "PAGEREF", bookmark: "b" }], ", see there."]).add("b", ["There"]).bookmark("b", "b", 0, 5).bookmark("see", "a", 11, 14);
  const { blocks, bookmarks } = withPageNumbers(d.doc, () => "121");
  expect(textOfRuns((blocks[0] as Paragraph).runs).slice(bookmarks!.see!.start.offset, bookmarks!.see!.end.offset)).toBe("see");
});

describe("two people at once", () => {
  /** Each made `ops` on `doc`; the server put `mine` first. */
  const both = (doc: Document, mine: Op[], theirs: Op[]): Document =>
    applyOps(doc, [...mine, ...theirs.flatMap((op) => mine.reduce((ops, m) => ops.flatMap((o) => transformOp(o, m, "right")), [op]))]);

  it("inserting captions get one numbering, whoever comes first", () => {
    const d = new Doc().figure("a").figure("b");
    const add = (id: string, index: number): Op[] => {
      const block = d.para(id, ["Figure ", [`n-${id}`, { type: "SEQ", label: "Figure" }], `: ${id}`]);
      return [{ type: "insertBlock", index, block }];
    };
    const [x, y] = [add("x", 0), add("y", 2)];
    for (const doc of [both(d.doc, x, y), both(d.doc, y, x)]) expect(reads(doc)).toEqual(["Figure 1: x", "Figure 2: a", "Figure 3: b", "Figure 4: y"]);
  });

  it("a reference keeps to the text it was made for", () => {
    const d = new Doc().figure("a");
    const range = { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 8 } };
    const sets: Op[] = [{ type: "setBookmark", name: "_Ref1", range }, { type: "setBookmark", name: "_Ref1", range: { ...range, whole: true } }];
    for (const set of sets) for (const b of [
      { type: "insertText", at: { blockId: "a", offset: 0 }, text: "See " },
      { type: "insertText", at: { blockId: "a", offset: 8 }, text: " b" },
      { type: "splitParagraph", at: { blockId: "a", offset: 8 }, newBlockId: "n" },
      { type: "splitParagraph", at: { blockId: "a", offset: 0 }, newBlockId: "n" },
      { type: "deleteRange", blockId: "a", start: 3, end: 10 },
      { type: "removeBlock", blockId: "a" },
    ] as Op[]) {
      const where = ({ lost: _, ...r }: BookmarkRange) => r;
      const after = where(both(d.doc, [b], [set]).bookmarks!._Ref1!);
      expect(after, JSON.stringify(b)).toEqual(where(applyOps(d.doc, [set, b]).bookmarks!._Ref1!));
    }
  });
});

describe("lists", () => {
  it("list the captions of one label, and read as those do now", () => {
    const d = new Doc().figure("a").figure("b").add("t", ["Table ", ["nt", { type: "SEQ", label: "Table" }], ": T"]);
    const instruction = buildTocInstruction({ useOutlineLevels: false, hyperlinks: true, hideInWeb: true, captions: { label: "Figure" } });
    expect(instruction).toBe(' TOC \\h \\z \\c "Figure" ');
    expect(parseTocInstruction(instruction).captions).toEqual({ label: "Figure" });
    const entries = buildCaptionList(d.doc, "l", instruction);
    expect(entries.map((p) => textOfRuns(p.runs))).toEqual(["Figure 1: a", "Figure 2: b"]);
    const doc = applyOps(d.doc, [
      { type: "setTocList", tocId: "l", instruction },
      ...entries.map((block, index): Op => ({ type: "insertBlock", index, block })),
      { type: "removeBlock", blockId: "a" },
      { type: "insertText", at: { blockId: "b", offset: 11 }, text: "!" },
    ]);
    expect(reads(doc)).toEqual(["Figure 1: a", "Figure 1: b!", "Figure 1: b!", "Table 1: T"]);
    expect(doc.tocs).toEqual({ l: { instruction } });
    expect(applyOps(doc, [{ type: "setTocList", tocId: "l", instruction: null }]).tocs).toBeUndefined();
    expect(buildCaptionList(new Doc().doc, "l", instruction).map((p) => textOfRuns(p.runs))).toEqual([NO_CAPTIONS]);
    expect(buildCaptionList(d.doc, "l", ' TOC \\h \\a "Figure" ').map((p) => textOfRuns(p.runs))).toEqual(["a", "b"]);
  });

  it("show the numbers of headings as they are now", () => {
    const d = new Doc().heading("A", 1).heading("B", 1);
    d.doc.lists = { h: headingListDefinition(d.doc, "decimal") };
    const entries = buildTocParagraphs(d.doc, { title: null });
    expect(entries.map((p) => textOfRuns(p.runs))).toEqual(["1\u2002A", "2\u2002B"]);
    d.doc.blocks.push(...entries);
    expect(reads(applyOps(d.doc, [{ type: "removeBlock", blockId: "A" }]))).toEqual(["B", "1\u2002A", "1\u2002B"]);
    expect(reads({ ...d.doc, lists: {} })).toEqual(["A", "B", "A", "B"]);
  });

  it("knows its own labels and ways of numbering", () => {
    const d = new Doc().add("p", ["My chart ", ["n", { type: "SEQ", label: "My_chart" }]]);
    expect(captionLabels(d.doc)).toEqual(["Figure", "Table", "Equation", "My chart"]);
    expect(headingNumberingOf(d.doc)).toBe("none");
    for (const kind of ["decimal", "outline", "chapter"] as const) {
      const doc: Document = { ...d.doc, lists: { h: headingListDefinition(d.doc, kind) } };
      doc.stylesheet = { ...doc.stylesheet!, styles: doc.stylesheet!.styles.map((s) => (s.id === "Heading1" ? { ...s, para: { ...s.para, list: { listId: "h", level: 0 } } } : s)) };
      expect(headingNumberingOf(doc)).toBe(kind);
    }
  });
});

describe("merging a document with itself", () => {
  it("keeps the references of each half to itself", () => {
    const d = new Doc().figure("a").add("see", [["r", ref("_Ref1")]]).bookmark("_Ref1", "a", 0, 8);
    const { doc } = mergeDocuments(d.doc, d.doc, { sectionBreak: "none" });
    expect(reads(doc)).toEqual(["Figure 1: a", "Figure 1", "Figure 2: a", "Figure 2"]);
    for (const f of Object.values(doc.fields!)) if (f.spec?.type === "REF") expect(f.instruction).toContain(f.spec.bookmark);
  });
});

describe("offsets", () => {
  // "ab[9]cd[]ef" shown as "ab[1234]cd[]ef" with the last stretch hidden: model 2–3, 5–7.
  const ranges = [{ start: 2, end: 3, text: "1234" }, { start: 5, end: 7, text: "" }];
  it("go from what is shown to the model and back", () => {
    expect([0, 2, 3, 5, 6, 8, 9].map((o) => toModelOffset(ranges, o))).toEqual([0, 2, 2, 2, 3, 5, 8]);
    expect([3, 5, 8].map((o) => toModelOffset(ranges, o, true))).toEqual([3, 3, 7]);
    expect([0, 2, 3, 5, 6, 7, 8].map((o) => toShownOffset(ranges, o))).toEqual([0, 2, 6, 8, 8, 8, 9]);
  });
  it("don't count the empty run that a field leaves behind", () => {
    const { doc } = new Doc().figure("f", "").add("page", [["p", { type: "PAGEREF", bookmark: "b" }]]).bookmark("b", "f", 0, 3);
    const after = applyOps(doc, [
      { type: "splitParagraph", at: { blockId: "f", offset: 8 }, newBlockId: "next" },
      { type: "splitParagraph", at: { blockId: "page", offset: 1 }, newBlockId: "last" },
    ]);
    expect(["next", "last"].map((id) => bodyParagraphs(after).find((p) => p.id === id)!.runs[0])).toMatchObject([{ text: "", style: { fieldId: "n-f" } }, { text: "", style: { fieldId: "p" } }]);
    expect(captionsOf(after).map((c) => c.paragraph.id)).toEqual(["f"]);
    expect(bodyParagraphs(withPageNumbers(after, () => "121")).map((p) => textOfRuns(p.runs))).toEqual(["Figure 1", "", "121", ""]);
  });
  it("give each part of a broken stretch its own place", () => {
    const wide = [{ start: 2, end: 5, text: "123456" }];
    expect(modelRange(wide, 0, 2)).toEqual({ start: 0, end: 2, inRange: false });
    expect(modelRange(wide, 2, 5)).toEqual({ start: 2, end: 3, inRange: true });
    expect(modelRange(wide, 5, 8)).toEqual({ start: 3, end: 5, inRange: true });
    expect(modelRange(wide, 8, 10)).toEqual({ start: 5, end: 7, inRange: false });
    expect(modelRange(ranges, 6, 8)).toEqual({ start: 3, end: 5, inRange: false });
    expect(modelRange(ranges, 8, 10)).toEqual({ start: 7, end: 9, inRange: false });
  });
});
