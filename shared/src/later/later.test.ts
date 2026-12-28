import { describe, expect, it } from "vitest";
import type { Block, Document, Paragraph, TableBlock } from "../model/document";
import type { Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { tryApplyEdit } from "../replay";
import type { CommentThread, ReviewLayer, Suggestion } from "../review/model";
import { commentsIn, laterVersion, onTopOf, type Reviewed } from "./index";
import { blocksIn } from "./pair";

const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text: string, more: object = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style }],
  style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 }, ...more,
});
const table = (id: string, ...rows: [string, string][][]): TableBlock => ({ kind: "table", id, revision: 0, rows: rows.map((cells) => ({ cells: cells.map(([c, text]) => ({ id: c, blocks: [para(`${c}p`, text)] })) })) });
const document = (blocks: Block[], more: object = {}): Document =>
  ({ section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, blocks, ...more }) as Document;
const ann = { id: "ann", firstName: "Ann", lastName: "" };
const at = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
const talk = (id: string, anchor: ReturnType<typeof at>, text = id, createdAt = 5000): CommentThread => ({ id, status: "open", anchor, comments: [{ id: `${id}-1`, author: ann, body: [{ text, style }], createdAt }] });
const reviewed = (doc: Document, review: Partial<ReviewLayer> = {}): Reviewed => ({ doc, review: { docId: "", baseVersion: 0, suggestions: [], threads: [], ...review } });

/** As a file is read: every part has a new number, from the beginning. */
function asFile({ doc, review }: Reviewed): Reviewed {
  const ids = new Map<string, string>();
  for (const b of blocksIn(doc)) {
    ids.set(b.id, `i${ids.size}`);
    if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) ids.set(c.id, `i${ids.size}`);
  }
  return JSON.parse(JSON.stringify({ doc, review }), (key, v: unknown) => ((key === "id" || key === "blockId") && typeof v === "string" ? (ids.get(v) ?? v) : v)) as Reviewed;
}
const texts = (doc: Document): string[] => [...blocksIn(doc)].flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : []));
const ids = (blocks: readonly Block[]): string[] => blocks.map((b) => b.id);
const all = (doc: Document): string[] => [...blocksIn(doc)].flatMap((b) => [b.id, ...(b.kind === "table" ? b.rows.flatMap((r) => r.cells.map((c) => c.id)) : [])]);
function done<T>(steps: Generator<void, T>): T {
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
  }
}
const read = (now: Reviewed, file: Reviewed, own: Reviewed | undefined = asFile(now)) => done(laterVersion(now, asFile(file), own, "new"));

describe("a file in the place of a document", () => {
  it("is the same if it says the same, whether or not we wrote it", () => {
    const now = reviewed(document([para("a", "One"), table("t", [["c", "x"], ["d", "y"]]), para("b", "Two")]));
    for (const own of [asFile(now), undefined]) {
      const later = read(now, now, own);
      expect(later.same).toBe(true);
      expect(later.doc).toEqual(now.doc);
    }
  });

  it("gives parts the ids of what they are a later form of, and never the same one twice", () => {
    const now = reviewed(document([para("a", "The first of the paragraphs here"), para("b", "Another one, about the weather"), para("c", "The last of them all")]));
    const then = reviewed(document([para("x", "Quite new"), para("a", "The first of the paragraphs in here"), para("y", "Also new, and longer than that"), para("b", "Another one, about the weather"), para("b2", "Another one, about the weather"), para("c", "The last of all")]));
    const { doc, same } = read(now, then);
    expect(same).toBe(false);
    expect(texts(doc)).toEqual(texts(then.doc));
    expect([1, 3, 5].map((i) => doc.blocks[i]!.id)).toEqual(["a", "b", "c"]);
    expect(new Set(ids(doc.blocks)).size).toBe(6);
  });

  it("knows a paragraph by the id that Word gave it, however different and wherever it is", () => {
    const now = reviewed(document([para("a", "Alpha", { paraId: "0000000A" }), para("b", "Beta", { paraId: "0000000B" }), para("c", "Gamma")]));
    const { doc } = read(now, reviewed(document([para("b", "Beta", { paraId: "0000000B" }), para("a", "Something else entirely", { paraId: "0000000A" }), para("c", "Gamma")])));
    expect(ids(doc.blocks)).toEqual(["b", "a", "c"]);
  });

  it("follows the rows and columns of a table", () => {
    const now = reviewed(document([table("t", [["a", "Name"], ["b", "Sum"]], [["c", "Apples"], ["d", "Twelve"]])]));
    const { doc } = read(now, reviewed(document([table("t", [["a", "Name"], ["x", "Unit"], ["b", "Sum"]], [["c", "Apples"], ["y", "kg"], ["d", "Twelve"]])])));
    const [t] = doc.blocks as [TableBlock];
    expect(t.id).toBe("t");
    expect(t.rows.map((r) => [r.cells[0]!.id, r.cells[2]!.id])).toEqual([["a", "b"], ["c", "d"]]);
    expect(new Set(all(doc)).size).toBe(all(doc).length);
  });

  it("keeps what our own file doesn't have, unless somebody took it out in Word", () => {
    const prompt = { fontFamily: "Georgia, serif" };
    const now = reviewed(document([para("a", "One"), para("b", "Two")], { sources: { s: { tag: "s" }, gone: { tag: "gone" } }, settings: { prompt } }));
    const lossy = (d: Document, sources: object): Document => {
      const { settings: _, ...rest } = d as Document & { settings?: unknown };
      return { ...rest, sources } as Document;
    };
    const own = asFile(reviewed(lossy(now.doc, { gone: { tag: "gone" } })));
    const later = done(laterVersion(now, asFile(reviewed(lossy(document([para("a", "One"), para("b", "Two!")]), {}))), own, "new"));
    expect(texts(later.doc)).toEqual(["One", "Two!"]);
    expect(later.doc.sources).toEqual({ s: { tag: "s" } });
    expect((later.doc as unknown as { settings: unknown }).settings).toEqual({ prompt });
  });

  it("doesn't take what Word says of its own accord for a change", () => {
    const [look, wide] = [{ ...style, bold: true }, { ...style, fontFamily: "Arial, serif" }];
    const said = (id: string, ...runs: [string, object][]): Paragraph => para(id, "", { runs: runs.map(([text, s]) => ({ text, style: { ...style, ...s } })) });
    const list = (more: object = {}) => ({ id: "l", levels: [{ format: "bullet", text: "", indentLeftPx: 24, hangingPx: 24, start: 1, ...more }] });
    const chart = { kind: "custom", id: "own", revision: 0, customType: "chart", data: {} } as Block;
    const at63 = 63_123;
    const now = reviewed(document([said("a", ["One ", {}], ["two", look], [" three", {}]), chart, para("b", "Four")], { lists: { l: list() } }), {
      threads: [talk("t", at("b", 0, 4), "Why?", at63)], suggestions: [{ id: "s", kind: "insert", anchor: at("a", 4, 7), author: ann, createdAt: at63 }],
    });
    const file = (first: [string, object][], word: object, gap: object, time: number, more: object) => {
      const bold = (s: object) => ("bold" in s ? { ...wide, bold: true } : wide);
      return asFile(reviewed(document([said("a", ...first.map(([text, s]): [string, object] => [text, { ...bold(s), ...word }])), para("gap", "", { runs: [{ text: "", style: { ...wide, ...word } }], ...gap }), said("b", ["Four", { ...wide, ...word }])], { lists: { l: list(more) } }), {
        threads: [talk("t", at("b", 0, 4), "Why?", time)], suggestions: [{ id: "s", kind: "insert", anchor: at("a", 4, 7), author: ann, createdAt: time }],
      }));
    };
    const three: [string, object][] = [["One ", {}], ["two", { bold: true }], [" three", {}]];
    const own = file(three, {}, {}, 63_000, {});
    const lang = { lang: { val: "en-US" } };
    const after = done(laterVersion(now, file(three, lang, { paraId: "7F4CE556" }, 60_000, { carried: { "w:lvlJc": "" } }), own, "new"));
    expect(ids(after.doc.blocks)).toEqual(["a", "own", "b"]);
    expect((after.doc.blocks[0] as Paragraph).runs).toEqual((now.doc.blocks[0] as Paragraph).runs.map((r) => ({ ...r, style: { ...r.style, ...lang } })));
    expect(after.suggestions).toEqual(now.review.suggestions);
    expect(commentsIn(after, now, [])).toEqual(now.review.threads);
    expect(Object.keys(after.doc.lists ?? {})).toEqual(["l"]);

    // What somebody did is one, also to the empty line that we wrote.
    const typed = done(laterVersion(now, file([["One ", {}], ["two", { bold: true }], [" three \u{1F600}", {}]], lang, { style: { ...para("x", "").style, pageBreakBefore: true } }, 60_000, {}), own, "new"));
    expect(texts(typed.doc)).toEqual(["One two three \u{1F600}", "", "Four"]);
    expect((typed.doc.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.fontFamily, r.style.bold])).toEqual([["One ", "Arial", false], ["two", "Arial", true], [" three \u{1F600}", "Arial", false]]);
  });

  it("takes a source with any name", () => {
    const sources = JSON.parse('{ "__proto__": { "tag": "__proto__" } }') as object;
    const later = read(reviewed(document([para("a", "One")], { sources })), reviewed(document([para("a", "Two")], { sources })));
    expect(Object.keys(later.doc.sources!)).toEqual(["__proto__"]);
  });

  it("leaves comments with their words, and says what the others were about", () => {
    const now = reviewed(document([para("a", "The quick brown fox"), para("b", "will go")]), { threads: [talk("fox", at("a", 16, 19)), talk("quick", at("a", 4, 9)), talk("b", at("b", 0, 4))] });
    const file = reviewed(document([para("a", "Look: the brown old fox")]));
    const threads = commentsIn(read(now, file), now, []);
    expect(threads.find((t) => t.id === "fox")).toMatchObject({ anchor: at("a", 20, 23) });
    expect(threads.find((t) => t.id === "quick")!.lost).toBeTruthy();
    expect(threads.find((t) => t.id === "b")).toMatchObject({ anchor: { start: { blockId: "a" } }, lost: expect.anything() });
  });

  it("adds comments and replies that are new, and not those that were deleted", () => {
    const doc = document([para("a", "The quick brown fox")]);
    const known = talk("known", at("a", 4, 9));
    const reply = { ...talk("r", at("a", 0, 1), "a reply", 9000).comments[0]!, author: { id: "word:Bob", firstName: "Bob", lastName: "" } };
    const now = reviewed(doc, { threads: [{ ...known, status: "resolved" }] });
    const deleted = talk("deleted", at("a", 0, 3), "deleted", 7000);
    const file = reviewed(doc, { threads: [{ ...known, id: "local-1", comments: [{ ...known.comments[0]!, id: "local-2" }, reply] }, { ...deleted, id: "local-3" }, talk("local-5", at("a", 10, 15), "new", 8000)] });
    const threads = commentsIn(read(now, file), now, deleted.comments);
    expect(threads.map((t) => [t.status, t.comments.map((c) => textOfRuns(c.body))])).toEqual([["resolved", ["known", "a reply"]], ["open", ["new"]]]);
    expect(threads[0]!.comments[0]).toEqual(known.comments[0]);
    expect(threads[1]!.anchor).toEqual(at("a", 10, 15));
  });

  it("puts comments and suggestions on the right words where the file has another page number", () => {
    const now = reviewed(document([para("a", "See page 1, please"), para("b", "End")]));
    const own = reviewed(document([para("a", "See page 119, please"), para("b", "End")]));
    const mark: Suggestion = { id: "local-9", kind: "delete", anchor: at("a", 12, 20), author: ann, createdAt: 1 };
    const file = reviewed(document([para("a", "See page 119, please"), para("b", "The end")]), { threads: [talk("local-1", at("a", 14, 20))], suggestions: [mark] });
    const later = read(now, file, asFile(own));
    expect(texts(later.doc)).toEqual(["See page 1, please", "The end"]);
    expect(commentsIn(later, now, [])[0]!.anchor).toEqual(at("a", 12, 18));
    expect(later.suggestions).toMatchObject([{ kind: "delete", anchor: at("a", 10, 18) }]);
  });

  it("carries over what was written and suggested meanwhile", () => {
    const suggestion = (id: string, blockId: string, from: number, to: number): Suggestion => ({ id, kind: "insert", anchor: at(blockId, from, to), author: ann, createdAt: 1 });
    const was = reviewed(document([para("a", "One two three"), para("b", "Four five six")]), { suggestions: [suggestion("old", "b", 5, 9)] });
    const later = read(was, reviewed(document([para("a", "Zero one two three"), para("b", "Four five six")]), { suggestions: was.review.suggestions }));
    const ops: Op[] = [{ type: "insertText", at: { blockId: "a", offset: 7 }, text: " (2)" }, { type: "insertText", at: { blockId: "b", offset: 0 }, text: "3, " }];
    const doc = ops.reduce((d, op) => tryApplyEdit(d, op)!.doc, was.doc);
    const now = reviewed(doc, { suggestions: [suggestion("old", "b", 8, 12), suggestion("mine", "a", 7, 11)] });
    const next = onTopOf(later, was, now, ops);
    expect(texts(next.doc)).toEqual(["Zero one two (2) three", "3, Four five six"]);
    expect(next.suggestions.map((s) => [s.id, s.anchor]).sort()).toEqual([["mine", at("a", 12, 16)], ["old", at("b", 8, 12)]]);
  });

  it("says what the file says after any edits, with ids that are there once", () => {
    let seed = 7;
    const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const words = ["river", "stone", "is", "a", "of", "bridge", "light", "the", "", "winter"];
    const line = (): string => Array.from({ length: random(9) }, () => words[random(words.length)]).join(" ");
    for (let round = 0; round < 300; round++) {
      let n = 0;
      const block = (): Block => (random(6) === 0 ? table(`t${n++}`, ...Array.from({ length: 1 + random(3) }, () => [[`c${n++}`, line()], [`c${n++}`, line()]] as [string, string][])) : para(`p${n++}`, line(), random(3) === 0 ? { paraId: `0000${1000 + n}` } : {}));
      const now = reviewed(document(Array.from({ length: 1 + random(9) }, block), { ...(random(2) ? {} : { footnotes: {} }) }));
      now.review.threads = now.doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && textOfRuns(b.runs).length > 2).map((p, i) => talk(`t${i}`, at(p.id, 1, 2), `c${i}`));
      const blocks = structuredClone(now.doc.blocks);
      for (let edits = random(6); edits > 0; edits--) {
        const i = random(blocks.length);
        const b = blocks[i];
        if (random(4) === 0) blocks.splice(i, 0, block());
        else if (random(4) === 0 && blocks.length > 1) blocks.splice(i, 1);
        else if (random(4) === 0) blocks.splice(random(blocks.length), 0, ...blocks.splice(i, 1));
        else if (b?.kind === "paragraph") b.runs = [{ text: `${textOfRuns(b.runs)} ${line()}`, style }];
        else if (b?.kind === "table") b.rows.splice(random(b.rows.length), random(2), { cells: [{ id: `c${n++}`, blocks: [para(`p${n++}`, line())] }, { id: `c${n++}`, blocks: [para(`p${n++}`, line())] }] });
      }
      const file = reviewed({ ...now.doc, blocks });
      const later = read(now, file, random(4) === 0 ? undefined : asFile(now));
      expect(texts(later.doc)).toEqual(texts(file.doc));
      expect(new Set(all(later.doc)).size).toBe(all(later.doc).length);
      const lengths = new Map([...blocksIn(later.doc)].map((b) => [b.id, b.kind === "paragraph" ? textOfRuns(b.runs).length : 0]));
      const threads = commentsIn(later, now, []);
      expect(threads).toHaveLength(now.review.threads.length);
      for (const { anchor } of threads) for (const p of [anchor.start, anchor.end]) expect(p.offset).toBeLessThanOrEqual(lengths.get(p.blockId) ?? -1);
    }
  });
});
