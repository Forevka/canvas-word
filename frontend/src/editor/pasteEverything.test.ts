// Everything that can stand in a document, cut and pasted: nothing may be different after it.
import { describe, expect, it } from "vitest";
import {
  applyEdit, blankDocument, buildInstruction, CARRIED_OBJECT, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, excerptOf, excerptOfObjects, makeDefaultStylesheet, noteFromFile, renumberedNotes, soundDocument, textOfRuns,
  type Block, type CharStyle, type Document, type Excerpt, type Paragraph, type ReviewLayer, type Run,
} from "@cw/shared";
import { everyPlace } from "../everyPlace";
import { copyObjects, copyRange } from "../input/clipboard";
import { readOwn, writeOwn } from "../input/ownClip";
import { readPasted } from "../input/pasteHtml";
import * as pasteMath from "../input/pasteMath";
import { dom } from "../input/test-dom";
import { deleteBackward, deleteImage, removeBlockObject } from "./commands";
import { insertPasted, plainLines } from "./paste";
import { insertExcerpt, isObject } from "./pasteExcerpt";
import type { Command, Transaction } from "./state";

const say = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...style } });
const line = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE } });

type Place = [block: string, offset: number];
function run(doc: Document, from: Place, to: Place, cmd: Command): { doc: Document; trn: Transaction } {
  const at = ([blockId, offset]: Place) => ({ blockId, offset });
  const trn = cmd({ doc, selection: { anchor: at(from), focus: at(to) } })!;
  const after = trn.ops.reduce((d, op) => applyEdit(d, op).doc, doc);
  return { doc: renumberedNotes(doc, after).reduce((d, op) => applyEdit(d, op).doc, after), trn };
}

const KEPT = ["fields", "footnotes", "endnotes", "sdts", "tocs", "lists", "sources", "bookmarks"] as const;
/** The text of a document with all that belongs to it, whatever its ids are. */
function plain(from: Document): Record<string, any> {
  const doc = soundDocument(from);
  const known = new Map<string, string>();
  const gather = (v: unknown): void => {
    if (typeof v !== "object" || v === null) return;
    if ("kind" in v && "revision" in v) known.set((v as Block).id, "block");
    if ("blocks" in v && "id" in v) known.set((v as { id: string }).id, "cell");
    Object.values(v).forEach(gather);
  };
  gather([doc.blocks, doc.footnotes, doc.endnotes]);
  for (const kind of KEPT) for (const id of Object.keys(doc[kind] ?? {})) known.set(id, kind);
  const [names, counts] = [new Map<string, string>(), new Map<string, number>()];
  const name = (id: string): string => {
    const kind = known.get(id)!;
    if (!names.has(id)) {
      counts.set(kind, (counts.get(kind) ?? 0) + 1);
      names.set(id, `${kind} ${counts.get(kind)}`);
    }
    return names.get(id)!;
  };
  const walk = (v: unknown, key = ""): unknown => {
    if (typeof v === "string") return /(^id|Id|Ref|^tag|^bookmark|^sdtPath)$/.test(key) && known.has(v) ? name(v) : key === "instruction" ? v.replace(/ (_\w+|Doe) /, " … ") : v;
    if (Array.isArray(v)) return v.map((x) => walk(x, key));
    if (typeof v !== "object" || v === null) return v;
    return Object.fromEntries(Object.entries(v).filter(([k, x]) => k !== "revision" && k !== "lost" && x !== undefined && !(x === false && k.startsWith("suppress"))).map(([k, x]) => [k, walk(x, k)]));
  };
  const blocks = walk(doc.blocks);
  // What nothing points to any more counts as gone.
  for (const [id, b] of Object.entries(doc.bookmarks ?? {})) if (names.has(b.start.blockId)) name(id);
  return { blocks, ...Object.fromEntries(KEPT.map((kind) => [kind, Object.fromEntries(Object.entries(doc[kind] ?? {}).filter(([id]) => names.has(id)).map(([id, v]) => [name(id), walk(v)]))])) };
}

const OBJECT = { xml: '<w:object r:id="rId1"/>', parts: { rId1: { path: "word/embeddings/oleObject1.bin", contentType: "application/octet-stream", relType: "oleObject", text: "", base64: "AA==", parts: {} } } };
const NAME = "Formula (MathType)";
const formula: Run = say("\uFFFC", { equation: { root: { type: "row", children: [{ type: "ident", text: "x" }] }, display: false } });
const object: Run = say("\uFFFC", { equation: { root: { type: "row", children: [{ type: "text", text: NAME }] }, display: false, object: { objectRef: "object0", widthPx: 30, heightPx: 20, raisePx: -5 } } });

/** `everyPlace` as an editor would have it: with notes that have numbers, and fields that say what they are. */
const whole = (): Document => {
  const doc = everyPlace();
  const { page, pages } = doc.fields!;
  doc.fields = { ...Object.fromEntries(Object.entries(doc.fields!).map(([id, f]) => [id, f.spec ? { ...f, instruction: buildInstruction(f.spec) } : f])), page2: { ...page!, id: "page2" }, pages2: { ...pages!, id: "pages2" } };
  const { object: _, ...control } = doc.sdts!.control!;
  doc.sdts = { control, object0: { type: "richText", object: OBJECT } };
  const special = doc.blocks.find((b): b is Paragraph => b.id === "special")!;
  special.runs = special.runs.map((r) =>
    r.style.footnoteRef || r.style.endnoteRef ? { ...r, text: "1" } : r.style.equation?.object ? object : /^pages?$/.test(r.style.fieldId ?? "") ? { ...r, style: { ...r.style, fieldId: `${r.style.fieldId}2` } } : r);
  doc.blocks.find((b) => b.id === "custom")!.id = "chart"; // not that of a field
  doc.blocks.find((b) => b.id === "own")!.id = "chart2"; // nor that of a note
  return soundDocument(JSON.parse(JSON.stringify(doc).replaceAll(',"omml":"<m:r/>","mathml":"<mi/>"', "")) as Document); // which only a host could write
};
const around = (doc: Document, ...blocks: Block[]): Document => ({ ...doc, blocks: [line("first", say("First")), ...blocks, line("end", say("End"))] });

/** From after "Fi" to before "nd". */
const taken = (doc: Document, cut = true, review: ReviewLayer = emptyReview("d")): Excerpt =>
  readOwn(writeOwn({ ...excerptOf(doc, review, { blockId: "first", offset: 2 }, { blockId: "end", offset: 1 })!, ...(cut ? { cut } : {}) }, "d"))!.excerpt;
const elsewhere = (): Document => ({ ...blankDocument(), stylesheet: makeDefaultStylesheet(), blocks: [line("x", say("Find"))] });
const intoOther = (excerpt: Excerpt, other = elsewhere()) => run(other, ["x", 2], ["x", 2], insertExcerpt(excerpt, { review: emptyReview("e") }));

const kinds = (): [string, Block][] => {
  const { blocks } = whole();
  const cellOf = (...inside: Block[]): Block => ({ kind: "table", id: "holder", revision: 0, rows: [{ cells: [{ id: "c1", blocks: inside }, { id: "c2", blocks: [line("beside", say("beside"))] }] }] });
  return [
    ...blocks.map((b): [string, Block] => [`${b.kind} "${b.id}"`, b]),
    ["cell with a formula, an object and a note", cellOf(line("inside", say("a "), formula, say(" b "), object, say("1", { footnoteRef: "fn" }), say("4", { fieldId: "page2" })))],
    ["cell with a control and a picture", cellOf({ ...line("inside", say("chosen", { sdtPath: ["control"] })), sdtPath: ["control"] }, blocks.find((b) => b.kind === "image")!)],
  ];
};

describe("whatever is cut and pasted", () => {
  it.each(kinds())("is as before in its document: %s", (_, block) => {
    const doc = around(whole(), block);
    const { doc: without } = run(doc, ["first", 2], ["end", 1], deleteBackward());
    expect(without.blocks.map((b) => b.kind === "paragraph" && textOfRuns(b.runs))).toEqual(["Find"]);
    const { doc: again } = run(without, ["first", 2], ["first", 2], insertExcerpt(taken(doc), { review: emptyReview("d"), same: true }));
    expect(plain(again)).toEqual(plain(doc));
  });

  it.each(kinds())("comes along into another document: %s", (_, block) => {
    const doc = around(whole(), block);
    const [had, has] = [plain(doc), plain(intoOther(taken(doc)).doc)];
    // Only what the other document can't know: a field of the host, the text that a reference
    // points at, and what is in an object. Of all that the text stays.
    const said = (v: unknown): string => JSON.stringify(v).replace(/"text":"([^"]*)"/g, "\0$1\0").replace(/[^\0]*\0([^\0]*)\0[^\0]*/g, "$1").replaceAll(`\uFFFC${NAME}`, NAME);
    expect(said(has.blocks)).toBe(said(had.blocks));
    const kindsIn = (p: typeof had, ...without: RegExp[]) => Object.values(p.fields as Document["fields"] & {}).map((f) => f.name).filter((n) => !without.some((w) => w.test(n)));
    expect(kindsIn(has)).toEqual(kindsIn(had, /^MINE$/, ...(block.id === "heading" ? [] : [/^(PAGE)?REF$/])));
    for (const kind of ["footnotes", "endnotes", "tocs", "lists"] as const) expect(has[kind]).toEqual(had[kind]);
    expect(has.blocks.map((b: Block) => b.kind)).toEqual(had.blocks.map((b: Block) => b.kind));
  });

  it("brings the entries of an index, and leaves no hidden blank of a field that stays behind", () => {
    const blank = (fieldId: string): Run => say(" ", { hidden: true, fieldId });
    const fields: Document["fields"] = Object.fromEntries(Object.entries({ entry: ' XE "Apple" ', number: " LISTNUM " }).map(([id, instruction]) => [id, { id, instruction, name: instruction.trim().split(" ")[0]!, kind: "builtin" }]));
    const doc = { ...around(whole(), line("p", say("An apple"), blank("entry"), blank("number"), say(" pie"))), fields };
    const said = (d: Document): (string | undefined)[][] => d.blocks.flatMap((b) => (b.kind === "paragraph" ? [b.runs.filter((r) => r.style.hidden).map((r) => d.fields?.[r.style.fieldId ?? ""]?.instruction)] : [])).filter((x) => x.length > 0);
    const review: ReviewLayer = { ...emptyReview("d"), suggestions: [{ id: "s", kind: "insert", anchor: { start: { blockId: "p", offset: 11 }, end: { blockId: "p", offset: 14 } }, author: { id: "a", firstName: "Ada", lastName: "" }, createdAt: 1 }] };
    const { doc: there, trn } = intoOther(taken(doc, false, review));
    expect(said(there)).toEqual([[' XE "Apple" ']]);
    expect(there.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : ""))).toEqual(["First", "An apple  pie", "End"]);
    expect(trn.reviewOps).toBeDefined();
    expect(said(run(doc, ["end", 1], ["end", 1], insertExcerpt(taken(doc, false), { review: emptyReview("d"), same: true })).doc)[1]).toEqual([' XE "Apple" ', " LISTNUM "]);
  });

  it("keeps saying of a note that it came from a file, whose text begins as it did there", () => {
    const { footnotes, ...doc } = whole();
    const excerpt = taken(around({ ...doc, footnotes: { fn2: footnotes!.fn! } }, line("noted", say("Text"), say("1", { footnoteRef: "fn2" }))));
    const { doc: once } = intoOther(excerpt);
    const { doc: twice } = run(once, ["x", 2], ["x", 2], insertExcerpt(excerpt, { review: emptyReview("e") }));
    const ids = Object.keys(twice.footnotes!);
    expect(ids).toHaveLength(2);
    expect(ids.every(noteFromFile)).toBe(true);
    expect(Object.keys(intoOther(taken(around(whole(), line("noted", say("1", { footnoteRef: "fn" }))))).doc.footnotes!).some(noteFromFile)).toBe(false);
  });

  it("comes along together with what refers to it", () => {
    const caption = line("caption", say("Figure "), say("1", { fieldId: "SEQ" }), say(": rivers"));
    const doc = around({ ...whole(), bookmarks: { _Ref1: { start: { blockId: "caption", offset: 0 }, end: { blockId: "caption", offset: 8 } } } }, caption, line("text", say("See "), say("Figure 1", { fieldId: "REF" }), say(" on page "), say("1", { fieldId: "PAGEREF" })));
    const [had, has] = [plain(doc), plain(intoOther(taken(doc)).doc)];
    expect(has.fields).toEqual(had.fields);
    expect(has.bookmarks).toEqual(had.bookmarks);
    expect(Object.keys(has.bookmarks)).toHaveLength(1);
  });
});

describe("a formula for other programs, and from them", () => {
  const { equation } = whole().blocks.find((b) => b.kind === "equation")! as Extract<Block, { kind: "equation" }>;
  const doc = around(whole(), line("in", say("So "), formula, say(" is, but "), object, say(" isn't")), { kind: "equation", id: "own-line", revision: 0, equation: { ...formula.style.equation!, display: true }, align: "center" }, line("mark", say("to 1")));
  const { html, text } = copyRange(doc, emptyReview("d"), { blockId: "first", offset: 2 }, { blockId: "end", offset: 1 });

  it("is MathML in the line and on its own, and an object is its name", () => {
    expect(html).toMatch(/So <\/span><span[^>]*><math [^>]*display="inline"><mi>x<\/mi><\/math><\/span><span[^>]*>&#32;is, but <\/span>/);
    expect(html).toMatch(/<p style="text-align:center"><math [^>]*display="block"><mi>x<\/mi><\/math><\/p>/);
    expect(html).toContain(NAME);
    expect(text).toBe(`rst\nSo x is, but ${NAME} isn't\nx\nto 1\nE`);
    expect(html + text).not.toContain("\uFFFC");
  });

  it("comes back from there, also into a cell, and its text is only text", () => {
    const said = (d: Document) => [...JSON.stringify(d.blocks).matchAll(/"display":(true|false)/g)].map((m) => m[1]);
    const pasted = readPasted(dom(html), html, pasteMath)!;
    const { doc: there } = run(elsewhere(), ["x", 2], ["x", 2], insertPasted(pasted));
    expect(there.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind))).toEqual(["First", `So \uFFFC is, but ${NAME} isn't`, "equation", "to 1", "End"]);
    expect(said(there)).toEqual(["false", "true"]);
    const table: Document = { ...elsewhere(), blocks: [{ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [line("x", say("Find"))] }] }] }] };
    expect(said(run(table, ["x", 2], ["x", 2], insertPasted(pasted)).doc)).toEqual(["false", "false"]);
    expect(plainLines("a\uFFFCb")[0]!.runs[0]!.text).toBe("ab");
  });

  it("never writes what a document has as the source of a part of it", () => {
    const parts = { ...equation, root: { ...equation.root, children: [{ type: "unknown" as const, mathml: "<img src=x onerror=alert(1)>", omml: "<w:instrText>DDEAUTO c:\\cmd</w:instrText>" }] } };
    const bad = around(whole(), line("in", say("a"), say("\uFFFC", { equation: { ...parts, display: false } })));
    expect(copyRange(bad, emptyReview("d"), { blockId: "first", offset: 2 }, { blockId: "end", offset: 1 }).html).not.toContain("onerror");
    expect(JSON.stringify(intoOther(taken(bad)).trn)).not.toMatch(/onerror|DDEAUTO/);
  });
});

describe("an object of another program", () => {
  const doc = (): Document => around(whole(), line("with", say("See "), object, say(" here")));
  const objectsIn = (d: Document) => [...JSON.stringify(d.blocks).matchAll(/"objectRef":"([^"]*)"/g)].map((m) => m[1]);
  const textIn = (d: Document) => d.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind)).join("|");

  it("can be copied within its document, where the copies share what it holds", () => {
    const { doc: twice, trn } = run(doc(), ["end", 3], ["end", 3], insertExcerpt(taken(doc(), false), { review: emptyReview("d"), same: true }));
    expect(objectsIn(twice)).toEqual(["object0", "object0"]);
    expect(trn.ops.filter((op) => op.type === "setSdtProps")).toEqual([]);
  });

  it("is its name in another document, also if that has an object with the same id", () => {
    const other = { ...elsewhere(), sdts: { object0: { type: "richText" as const, object: { ...OBJECT, xml: '<w:object r:id="rId2"/>' } } } };
    for (const into of [elsewhere(), other]) {
      const { doc: there } = intoOther(taken(doc()), into);
      expect(textIn(there)).toBe(`First|See ${NAME} here|End`);
      expect(objectsIn(there)).toEqual([]);
      expect(there.sdts).toEqual(into.sdts);
    }
  });

  it("can't be brought in by what says that it is from here", () => {
    const excerpt = taken(doc());
    excerpt.doc.sdts!.object0!.object!.xml = "<w:object>something else</w:object>";
    const { doc: there, trn } = run(doc(), ["end", 3], ["end", 3], insertExcerpt(excerpt, { review: emptyReview("d"), same: true }));
    expect(objectsIn(there)).toEqual(["object0"]);
    expect(JSON.stringify(trn)).not.toMatch(/something else|objectRef/);
  });

  it("leaves comments and suggestions where they were when only its name is left", () => {
    const at = (offset: number) => ({ blockId: "with", offset });
    const author = { id: "u1", firstName: "Ada", lastName: "L" };
    const review: ReviewLayer = {
      ...emptyReview("d"),
      suggestions: [{ id: "s", kind: "insert", anchor: { start: at(4), end: at(5) }, author, createdAt: 1 }],
      threads: [{ id: "t", anchor: { start: at(6), end: at(10) }, status: "open", comments: [{ id: "c", author, body: [say("Where?")], createdAt: 1 }] }],
    };
    const { doc: there, trn } = intoOther(taken(doc(), true, review));
    const marked = trn.reviewOps!.map((op) => {
      const { start, end } = op.type === "addSuggestion" ? op.s.anchor : op.type === "addThread" ? op.t.anchor : (undefined as never);
      return textOfRuns((there.blocks.find((b) => b.id === start.blockId) as Paragraph).runs).slice(start.offset, end.offset);
    });
    expect(marked).toEqual([NAME, "here"]);
  });

  it("is its name in the headers of a section that comes along, and in what a suggestion would bring back", () => {
    const row = { cells: [{ id: "r1", blocks: [line("in-row", object)] }] };
    const table: Block = { kind: "table", id: "t", revision: 0, rows: [row] };
    const d = around(whole(), { ...line("break", say("A section")), style: { ...DEFAULT_PARA_STYLE, sectionBreak: { type: "nextPage", props: { header: [line("h", object)] } } } }, table);
    const beside = { blockId: "in-row", offset: 0 };
    const review: ReviewLayer = {
      ...emptyReview("d"),
      suggestions: [{
        id: "s", kind: "structural", anchor: { start: beside, end: beside }, author: { id: "u1", firstName: "Ada", lastName: "L" }, createdAt: 1,
        structural: { blockId: "t", op: { type: "removeTableRow", tableId: "t", rowIndex: 1 }, inverse: { type: "insertTableRow", tableId: "t", rowIndex: 1, row: { cells: [{ id: "r2", blocks: [line("gone", object)] }] } } },
      }],
    };
    const { trn } = intoOther(taken(d, true, review));
    expect(trn.reviewOps).toHaveLength(1);
    expect(JSON.stringify(trn)).not.toMatch(/objectRef|\ufffc|\uFFFC|￼/);
    expect(JSON.stringify(trn).split(NAME)).toHaveLength(4);
  });
});

describe("an object that is selected", () => {
  const objects = whole().blocks.filter(isObject).map((b): [string, Block] => [b.kind, b]);
  const pick = (doc: Document, id: string, cut = false, review = emptyReview("d")): Excerpt =>
    readOwn(writeOwn({ ...excerptOfObjects(doc, review, new Set([id])), ...(cut ? { cut } : {}) }, "d"))!.excerpt;
  const kindsIn = (doc: Document) => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));

  it("is a picture, a shape, an equation or a block of the host", () => expect(new Set(objects.map(([kind]) => kind))).toEqual(new Set(["image", "shape", "equation", "custom"])));

  it.each(objects)("is as before when cut and pasted: %s", (kind, block) => {
    const doc = around(whole(), block);
    const { doc: without } = run(doc, ["first", 0], ["first", 0], kind === "image" ? deleteImage(block.id) : removeBlockObject(block.id));
    expect(kindsIn(without)).toEqual(["First", "End"]);
    const { doc: again } = run(without, ["end", 0], ["end", 0], insertExcerpt(pick(doc, block.id, true), { review: emptyReview("d"), same: true }));
    expect(plain(again)).toEqual(plain(doc));
  });

  it.each(objects)("comes into another document, also into a cell, with its caption staying behind: %s", (kind, block) => {
    const doc = around(whole(), block, line("caption", say("Figure 1")));
    const { doc: there } = intoOther(pick(doc, block.id));
    expect(kindsIn(there)).toEqual(["Fi", kind, "nd"]);
    const table: Document = { ...elsewhere(), blocks: [{ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [line("x", say("Find"))] }] }] }] };
    const cells = intoOther(pick(doc, block.id), table).doc.blocks.flatMap((b) => (b.kind === "table" ? b.rows[0]!.cells[0]!.blocks : []));
    expect(cells.map((b) => b.kind)).toEqual(["paragraph", kind]);
    expect(cells[1]!.id).not.toBe(block.id);
  });

  it("stands beside the first when it stands free on the page", () => {
    const doc = around(whole(), ...whole().blocks.filter((b) => b.kind === "image"));
    const image = doc.blocks.find((b) => b.kind === "image")!;
    let now = doc;
    const end = (): Place => [now.blocks.at(-1)!.id, 0];
    for (let i = 0; i < 2; i++) now = run(now, end(), end(), insertExcerpt(pick(doc, image.id), { review: emptyReview("d"), same: true })).doc;
    const [first, ...copies] = now.blocks.flatMap((b) => (b.kind === "image" && b.anchor ? [b.anchor.offsetXPx] : []));
    expect(copies.map((x) => x - first!).sort((a, b) => a - b)).toEqual([12, 24]);
  });

  it("leaves a control behind that has more in it, and takes its own", () => {
    const image = whole().blocks.find((b) => b.kind === "image")!;
    const controls = { sdts: { all: { type: "richText" as const }, own: { type: "richText" as const } } };
    const doc = around({ ...whole(), ...controls }, { ...image, sdtPath: ["all", "own"] }, { ...line("beside", say("beside")), sdtPath: ["all"] });
    const { doc: part } = excerptOfObjects(doc, emptyReview("d"), new Set([image.id]));
    expect(part.blocks[0]!.sdtPath).toEqual(["own"]);
    expect(Object.keys(part.sdts!)).toEqual(["own"]);
  });

  it("is itself for other programs, or its text or name", () => {
    const shape = whole().blocks.find((b) => b.kind === "shape")!;
    const chart: Block = { kind: "custom", id: "ch", revision: 0, customType: CARRIED_OBJECT, data: { label: "Chart", alt: "Sales", widthPx: 9, heightPx: 9, align: "left", xml: "", parts: {} } };
    const { text: _, alt: __, ...bare } = shape;
    const doc = around(whole(), chart, { ...shape, id: "said", text: { ...shape.text!, blocks: [line("in", say("Said"))] } }, { ...bare, id: "bare" }, ...whole().blocks.filter((b) => b.kind === "equation"));
    const copy = (...ids: string[]) => copyObjects(doc, emptyReview("d"), new Set(ids));
    expect(copy("ch")).toMatchObject({ text: "Chart: Sales", html: expect.stringContaining("Chart: Sales") });
    expect(copy("said").text).toBe("Said");
    expect(copy("bare").text).not.toBe("");
    expect(copy("ch", "said").text).toBe("Chart: Sales\nSaid");
    expect(copy(doc.blocks.find((b) => b.kind === "equation")!.id).html).toContain("<math");
  });
});
