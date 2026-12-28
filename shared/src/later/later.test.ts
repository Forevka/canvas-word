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
const read = (now: Reviewed, file: Reviewed, own: Reviewed = asFile(now)) => laterVersion(now, asFile(file), own, "new");
/** What `was` becomes if `file` is put in its place while others make these edits, one after the other. */
function meanwhile(was: Reviewed, file: Reviewed, ops: Op[], suggested: Suggestion[] = []): Reviewed {
  const doc = ops.reduce((d, op) => tryApplyEdit(d, op)!.doc, was.doc);
  const now: Reviewed = { doc, review: { ...was.review, suggestions: [...was.review.suggestions, ...suggested] } };
  const next = onTopOf(read(was, file), was, now, ops);
  return { doc: next.doc, review: { ...now.review, suggestions: next.suggestions, threads: commentsIn(next, now, []) } };
}
const custom = (id: string): Block => ({ kind: "custom", id, revision: 0, customType: "chart", data: { id } }) as unknown as Block;

describe("a file in the place of a document", () => {
  it("is the same if it says the same", () => {
    const now = reviewed(document([para("a", "One"), table("t", [["c", "x"], ["d", "y"]]), para("b", "Two")]));
    const later = read(now, now);
    expect(later.same).toBe(true);
    expect(later.doc).toEqual(now.doc);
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

  it("knows a table or picture that was moved, if there is only one like it", () => {
    const [t1, t2] = [table("t1", [["c1", "Apples"], ["d1", "Twelve"]]), table("t2", [["c2", "Quite another thing"], ["d2", "with other words"]])];
    const image = (id: string, mediaId: string): Block => ({ kind: "image", id, revision: 0, src: "", mediaId, widthPx: 100, heightPx: 50, align: "left" });
    const [a, b, c] = [para("a", "The first paragraph"), para("b", "One in the middle"), para("c", "Something at the end")];
    const was = reviewed(document([a, t1, image("i1", "one"), b, t2, image("i2", "two"), c]));
    const file = reviewed(document([a, t2, image("i2", "two"), b, t1, image("i1", "one"), c]));
    const next = meanwhile(was, file, [{ type: "insertText", at: { blockId: "c1p", offset: 0 }, text: "Red " }, { type: "setImageProps", blockId: "i1", patch: { align: "right" } }]);
    expect(ids(next.doc.blocks)).toEqual(["a", "t2", "i2", "b", "t1", "i1", "c"]);
    expect(texts(next.doc)).toEqual(["The first paragraph", "Quite another thing", "with other words", "One in the middle", "Red Apples", "Twelve", "Something at the end"]);
    expect(next.doc.blocks[5]).toMatchObject({ align: "right" });
    // One of two that say the same can be either.
    const twice = read(reviewed(document([a, t1, b, table("t3", [["c3", "Apples"], ["d3", "Twelve"]]), t2, c])), reviewed(document([a, t2, b, c, t1])));
    expect(new Set(all(twice.doc)).size).toBe(all(twice.doc).length);
    expect(texts(twice.doc)).toHaveLength(7);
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
    const later = laterVersion(now, asFile(reviewed(lossy(document([para("a", "One"), para("b", "Two!")]), {}))), own, "new");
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
    const after = laterVersion(now, file(three, lang, { paraId: "7F4CE556" }, 60_000, { carried: { "w:lvlJc": "" } }), own, "new");
    expect(ids(after.doc.blocks)).toEqual(["a", "own", "b"]);
    expect((after.doc.blocks[0] as Paragraph).runs).toEqual((now.doc.blocks[0] as Paragraph).runs.map((r) => ({ ...r, style: { ...r.style, ...lang } })));
    expect(after.suggestions).toEqual(now.review.suggestions);
    expect(commentsIn(after, now, [])).toEqual(now.review.threads);
    expect(Object.keys(after.doc.lists ?? {})).toEqual(["l"]);

    // What somebody did is one, also to the empty line that we wrote.
    const typed = laterVersion(now, file([["One ", {}], ["two", { bold: true }], [" three \u{1F600}", {}]], lang, { style: { ...para("x", "").style, pageBreakBefore: true } }, 60_000, {}), own, "new");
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

  it("tells comments apart that somebody wrote within a minute, by where they are", () => {
    const doc = document([para("a", "The quick brown fox"), para("b", "will go"), para("c", "The slow green fox")]);
    const longer = document([para("a", "The very quick brown fox"), para("b", "will go"), para("c", "Look: the slow green fox")]);
    const [first, second] = [talk("first", at("a", 4, 9), "Fix this"), talk("second", at("c", 4, 8), "Fix this", 6000)];
    const edited = (t: CommentThread): CommentThread => ({ ...t, comments: t.comments.map((c) => ({ ...c, body: [{ text: `${t.id}, edited`, style }] })) });
    const reply = { ...talk("r", at("a", 0, 1), "Done", 90_000).comments[0]!, author: { id: "word:Bob", firstName: "Bob", lastName: "" } };
    const after = (here: CommentThread[], there: CommentThread[], file: Document, gone: CommentThread[] = []) =>
      commentsIn(read(reviewed(doc, { threads: here }), reviewed(file, { threads: there })), reviewed(doc, { threads: here }), gone.flatMap((t) => t.comments))
        .map((t) => [t.id, textOfRuns((file.blocks.find((b) => b.id === t.anchor.start.blockId) as Paragraph).runs).slice(t.anchor.start.offset, t.anchor.end.offset), ...t.comments.map((c) => textOfRuns(c.body))]);
    const moved = [{ ...first, anchor: at("a", 9, 14) }, { ...second, anchor: at("c", 10, 14) }];
    for (const [file, threads] of [[doc, [first, second]], [longer, moved]] as const) {
      const [x, y] = threads as [CommentThread, CommentThread];
      // Deleted here, or in Word.
      expect(after([second], [x, y], file, [first])).toEqual([["second", "slow", "Fix this"]]);
      expect(after([first], [x, y], file, [second])).toEqual([["first", "quick", "Fix this"]]);
      expect(after([first, second], [y], file)).toEqual([["first", "quick", "Fix this"], ["second", "slow", "Fix this"]]);
      // Edited here, one or both, or one while the other was deleted, and answered in Word.
      expect(after([edited(first), edited(second)], [x, y], file)).toEqual([["first", "quick", "first, edited"], ["second", "slow", "second, edited"]]);
      expect(after([edited(first), second], [x, y], file)).toEqual([["first", "quick", "first, edited"], ["second", "slow", "Fix this"]]);
      expect(after([edited(second)], [x, { ...y, comments: [...y.comments, reply] }], file, [first])).toEqual([["second", "slow", "second, edited", "Done"]]);
    }
    // One that was moved in Word still moves.
    expect(after([first], [{ ...first, anchor: at("c", 4, 8) }], doc)).toEqual([["first", "slow", "Fix this"]]);
  });

  it("knows comments and suggestions again where one side says the time in another time zone", () => {
    const [doc, changed] = [document([para("a", "One two three two"), para("b", "Four")]), document([para("a", "One two three two"), para("b", "Four, five")])];
    const t = Date.UTC(2026, 6, 1, 10, 0, 7);
    const insert = (id: string, from: number, createdAt: number): Suggestion => ({ id, kind: "insert", anchor: at("a", from, from + 3), author: ann, createdAt });
    const at0 = (by: number): Partial<ReviewLayer> => ({
      suggestions: [insert("s", 4, t + by), insert("s2", 14, t + by + 900_000)],
      threads: [talk("t", at("a", 0, 3), "Why?", t + by), talk("t2", at("b", 0, 2), "Why?", t + by + 900_000)],
    });
    const after = (here: Partial<ReviewLayer>, there: Partial<ReviewLayer>, gone: CommentThread[] = [], file = changed) => {
      const now = reviewed(doc, here);
      const later = read(now, reviewed(file, there));
      return { later, comments: commentsIn(later, now, gone.flatMap((x) => x.comments)) };
    };
    const hour = 3_600_000;
    // An older version read the time of where somebody was, and now the file says it in UTC, or the other way round.
    for (const by of [3 * hour, -3 * hour, 5.75 * hour, 14 * hour, -12 * hour]) {
      const { later, comments } = after(at0(0), at0(by));
      expect(later.suggestions).toEqual(at0(0).suggestions);
      expect(comments).toEqual(at0(0).threads);
      expect(after(at0(0), at0(by), [], doc).later.same).toBe(true);
    }
    // It can also be a new one with the same words as one that was deleted here, and must not get lost.
    const [deleted, again] = [talk("deleted", at("a", 0, 3), "Why?", t), talk("again", at("a", 0, 3), "Why?", t + hour)];
    expect(after({}, { threads: [again] }, [deleted]).comments).toMatchObject([{ anchor: again.anchor, comments: [{ createdAt: t + hour }] }]);
    expect(after({}, { threads: [deleted, again] }, [deleted]).comments).toMatchObject([{ comments: [{ createdAt: t + hour }] }]);
    // No time zone is like that.
    for (const by of [15 * hour, hour + 60_000]) {
      const { later, comments } = after(at0(0), at0(by));
      expect(later.suggestions.map((s) => s.id)).not.toContain("s");
      expect(comments).toHaveLength(4);
    }
    // Which of two it is nobody can tell, on either side.
    const [one, two, other] = [talk("one", at("a", 0, 3), "Why?", t), talk("two", at("a", 0, 3), "Why?", t + hour), talk("other", at("a", 0, 3), "Why?", t + 3 * hour)];
    expect(after({ threads: [one, two] }, { threads: [other] }).comments).toHaveLength(3);
    expect(after({ threads: [other] }, { threads: [one, two] }).comments).toHaveLength(3);
    expect(after({ threads: [one] }, { threads: [other] }).comments).toEqual([one]);
    // At another place it is another one: written here since the file was saved, and in Word an hour later.
    const why = (id: string, by: number) => ({ ...talk(id, at("a", 0, 3), "Why?", t + by).comments[0]!, id });
    const [first, second] = [talk("first", at("a", 0, 3), "See this", t - hour), talk("second", at("b", 0, 2), "And this", t - hour)];
    const places = (threads: CommentThread[]) => threads.map((x) => [x.anchor.start.blockId, x.anchor.start.offset, ...x.comments.map((c) => textOfRuns(c.body))]);
    expect(places(after({ threads: [one] }, { threads: [talk("new", at("b", 0, 2), "Why?", t + hour)] }).comments)).toEqual([["a", 0, "Why?"], ["b", 0, "Why?"]]);
    expect(places(after({ threads: [one] }, { threads: [talk("new", at("a", 4, 7), "Why?", t + hour)] }).comments)).toEqual([["a", 0, "Why?"], ["a", 4, "Why?"]]);
    const answered = (x: CommentThread, by: number): CommentThread => ({ ...x, comments: [...x.comments, why(`${x.id}-2`, by)] });
    expect(places(after({ threads: [answered(first, 0), second] }, { threads: [first, answered(second, hour)] }).comments)).toEqual([["a", 0, "See this", "Why?"], ["b", 0, "And this", "Why?"]]);
    expect(places(after({ threads: [answered(first, 0), second] }, { threads: [answered(first, hour), second] }).comments)).toEqual([["a", 0, "See this", "Why?"], ["b", 0, "And this"]]);
    const marked = after({ suggestions: [insert("s", 4, t)] }, { suggestions: [insert("new", 14, t + hour)] }).later.suggestions;
    expect(marked.map((x) => [x.id === "s", x.anchor.start.offset, x.createdAt])).toEqual([[false, 14, t + hour]]);
  });

  it("doesn't take a comment without a time for one at another place", () => {
    const doc = document(Array.from({ length: 5 }, (_, i) => para(`p${i + 1}`, `Paragraph number ${i + 1}`)));
    const [ok, more] = [talk("ok", at("p1", 0, 9), "OK", 0), talk("new", at("p5", 0, 9), "OK", 0)];
    const after = (here: CommentThread[], there: CommentThread[], gone: CommentThread[] = []) => {
      const now = reviewed(doc, { threads: here });
      return commentsIn(read(now, reviewed(doc, { threads: there })), now, gone.flatMap((t) => t.comments)).map((t) => [t.anchor.start.blockId, ...t.comments.map((c) => textOfRuns(c.body))]);
    };
    expect(after([], [more], [ok])).toEqual([["p5", "OK"]]);
    expect(after([ok], [more])).toEqual([["p1", "OK"], ["p5", "OK"]]);
    expect(after([ok], [ok])).toEqual([["p1", "OK"]]);
    // A reply that is deleted from one thread in Word and written in another.
    const [first, second] = [talk("first", at("p1", 0, 9), "See this", 0), talk("second", at("p3", 0, 9), "And this", 0)];
    const done = (t: CommentThread): CommentThread => ({ ...t, comments: [...t.comments, { ...ok.comments[0]!, id: `${t.id}-2`, body: [{ text: "Done", style }] }] });
    expect(after([done(first), second], [first, done(second)])).toEqual([["p1", "See this", "Done"], ["p3", "And this", "Done"]]);
    expect(after([done(first), second], [done(first), second])).toEqual([["p1", "See this", "Done"], ["p3", "And this"]]);
  });

  it("keeps comments with their paragraphs when a long document was translated", () => {
    const n = 500;
    const now = reviewed(document(Array.from({ length: n }, (_, i) => para(`p${i}`, `the number ${i} is here`))), { threads: Array.from({ length: n }, (_, i) => talk(`t${i}`, at(`p${i}`, 4, 10))) });
    const translated = (count: number) => reviewed(document(Array.from({ length: count }, (_, i) => para(`x${i}`, `ось \u2116${i}x`))));
    const later = read(now, translated(n));
    expect(ids(later.doc.blocks)).toEqual(ids(now.doc.blocks));
    expect(texts(later.doc)).toEqual(texts(translated(n).doc));
    expect(commentsIn(later, now, []).map((t) => t.anchor.start.blockId)).toEqual(now.review.threads.map((t) => t.anchor.start.blockId));
    // With one more there is no telling which is which.
    expect(ids(read(now, translated(n + 1)).doc.blocks).filter((id) => id.startsWith("p"))).toEqual([]);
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

  it("keeps a paragraph that somebody typed in or divided while it was deleted in Word", () => {
    const a = para("a", "The first of them");
    const b = para("b", "And here is the end", { runs: [{ text: "And here is the end", style: { ...style, fieldId: "f" } }] });
    const mark: Suggestion = { id: "s", kind: "delete", exact: true, anchor: at("b", 4, 8), author: ann, createdAt: 1 };
    const was = reviewed(document([a, b, para("gone", "Nobody touched this")], { fields: { f: { id: "f", name: "PAGE", instruction: " PAGE ", kind: "builtin" } } }), { suggestions: [mark], threads: [talk("t", at("b", 9, 11))] });
    const next = meanwhile(was, reviewed(document([a])), [
      { type: "insertText", at: { blockId: "b", offset: 19 }, text: " TYPED" },
      { type: "splitParagraph", at: { blockId: "b", offset: 25 }, newBlockId: "n" },
      { type: "insertText", at: { blockId: "n", offset: 0 }, text: "A whole new paragraph" },
    ]);
    expect(texts(next.doc)).toEqual(["The first of them", "And here is the end TYPED", "A whole new paragraph"]);
    expect(ids(next.doc.blocks)).toEqual(["a", "b", "n"]);
    expect(next.review.suggestions).toMatchObject([{ id: "s", anchor: at("b", 4, 8) }]);
    expect(next.review.threads).toMatchObject([{ id: "t", anchor: at("b", 9, 11) }]);
    expect(Object.keys(next.doc.fields ?? {})).toEqual(["f"]);
  });

  it("keeps it with what it was in, or beside that", () => {
    const type = (blockId: string): Op => ({ type: "insertText", at: { blockId, offset: 0 }, text: "Typed " });
    const t = table("t", [["c", "one"], ["d", "two"]], [["e", "three"], ["f", "four"]]);
    const full = document([para("a", "Before"), t, para("z", "Behind")], {
      section: { ...document([]).section, header: [para("h", "A header"), para("h2", "Its second line")] }, footnotes: { n: [para("np", "A note")] },
    });
    (full.blocks[2] as Paragraph).runs.push({ text: "1", style: { ...style, footnoteRef: "n" } as typeof style });
    // All of the table was deleted, so all of it is back.
    const without = (blocks: Block[]) => reviewed({ ...full, blocks });
    const whole = meanwhile(reviewed(full), without([full.blocks[0]!, full.blocks[2]!]), [type("ep"), type("dp")]);
    expect(ids(whole.doc.blocks)).toEqual(["a", "t", "z"]);
    expect(texts(whole.doc).slice(1, 5)).toEqual(["one", "Typed two", "Typed three", "four"]);
    // Only its row was.
    const row = meanwhile(reviewed(full), without([full.blocks[0]!, { ...t, rows: [t.rows[0]!] }, full.blocks[2]!]), [type("ep")]);
    expect(ids(row.doc.blocks)).toEqual(["a", "t", "ep", "z"]);
    expect(texts(row.doc)).toContain("Typed three");
    // A header, and a note whose number went with its paragraph.
    const header = meanwhile(reviewed(full), reviewed({ ...full, section: document([]).section }), [type("h2")]);
    expect(texts(header.doc)).toContain("Typed Its second line");
    const note = meanwhile(reviewed(full), without(full.blocks.slice(0, 2)), [type("np")]);
    expect(ids(note.doc.blocks)).toEqual(["a", "t", "z"]);
    expect(note.doc.footnotes!.n!.map((p) => textOfRuns(p.runs))).toEqual(["Typed A note"]);
    // Only its number was deleted, or only the text of a box: what they were at is there.
    const number = meanwhile(reviewed(full), without([full.blocks[0]!, t, para("z", "Behind")]), [type("np")]);
    expect(ids(number.doc.blocks)).toEqual(["a", "t", "z", "np"]);
    expect(texts(number.doc)).toContain("Typed A note");
    const box = { kind: "shape", id: "box", revision: 0, geometry: "rect", widthPx: 90, heightPx: 90, text: { blocks: [para("in", "In a box")] } } as unknown as Block;
    const { text: _, ...empty } = box as unknown as { text: unknown };
    const boxed = meanwhile(reviewed(document([para("a", "Before"), box])), reviewed(document([para("a", "Before"), empty as unknown as Block])), [type("in")]);
    expect(texts(boxed.doc)).toEqual(["Before", "Typed In a box"]);
    // Several lines of it, not typed in their order, and one that has a note that somebody typed in too.
    const noted = (id: string, text: string, footnoteRef: string): Paragraph => ({ ...para(id, text), runs: [{ text, style }, { text: "1", style: { ...style, footnoteRef } as typeof style }] });
    const notes = { footnotes: { m: [para("m1", "First line"), para("m2", "Second line"), para("m3", "Third line")] } };
    const lines = meanwhile(reviewed(document([noted("a", "Before", "m")], notes)), reviewed(document([para("a", "Before")])), [type("m3"), type("m1")]);
    expect(texts(lines.doc)).toEqual(["Before", "Typed First line", "Typed Third line"]);
    const inBox = { ...box, text: { blocks: [noted("in", "In a box", "m"), para("in2", "Below it")] } } as unknown as Block;
    const twice = meanwhile(reviewed(document([para("a", "Before"), inBox], notes)), reviewed(document([para("a", "Before"), empty as unknown as Block])), [type("m2"), type("in2"), type("in"), type("m1")]);
    expect(ids(twice.doc.blocks)).toEqual(["a", "box", "in", "in2"]);
    expect(twice.doc.footnotes!.m!.map((p) => textOfRuns(p.runs))).toEqual(["Typed First line", "Typed Second line", "Third line"]);
    const inRow = { ...t, rows: [t.rows[0]!, { cells: [{ id: "e", blocks: [noted("ep", "three", "m")] }, t.rows[1]!.cells[1]!] }] };
    const rowTwice = meanwhile(reviewed(document([para("a", "Before"), inRow], notes)), reviewed(document([para("a", "Before"), { ...t, rows: [t.rows[0]!] }])), [type("fp"), type("m1"), type("ep")]);
    expect(ids(rowTwice.doc.blocks)).toEqual(["a", "t", "ep", "fp"]);
    // A note that points to itself.
    const self = meanwhile(reviewed(document([noted("a", "Before", "m")], { footnotes: { m: [noted("m1", "A note", "m")] } })), reviewed(document([para("a", "Before")])), [type("m1")]);
    expect(ids(self.doc.blocks)).toEqual(["a", "m1"]);
    for (const { doc } of [whole, row, header, note, number, boxed, lines, twice, rowTwice, self]) expect(new Set(all(doc)).size).toBe(all(doc).length);
  });

  it("has everything that was typed once, whatever is gone from the file", () => {
    let seed = 11;
    const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const some = <T,>(most: number, make: () => T): T[] => Array.from({ length: 1 + random(most) }, make);
    for (let round = 0; round < 400; round++) {
      let n = 0;
      const footnotes: Record<string, Paragraph[]> = {};
      const line = (): Paragraph => para(`p${++n}`, `line ${n} says word${n}`);
      const noted = (): Paragraph => {
        const p = line();
        if (random(3) > 0) return p;
        footnotes[`n${n}`] = some(3, line);
        return { ...p, runs: [...p.runs, { text: "1", style: { ...style, footnoteRef: p.id.replace("p", "n") } as typeof style }] };
      };
      const block = (deep: number): Block => {
        const kind = deep > 2 ? 0 : random(4);
        if (kind === 1) return { kind: "table", id: `t${++n}`, revision: 0, rows: some(3, () => ({ cells: [0, 1].map(() => ({ id: `c${++n}`, blocks: some(2, () => block(deep + 1)) })) })) };
        if (kind === 2) return { kind: "shape", id: `s${++n}`, revision: 0, geometry: { preset: "rect" }, widthPx: 90, heightPx: 90, text: { blocks: some(3, noted) } } as unknown as Block;
        return noted();
      };
      const was = reviewed(document([line(), ...some(4, () => block(0)), line()], { footnotes }));
      // What somebody deletes in Word: blocks, rows, all of the text in a box, the number of a note, lines of a note.
      const used = new Set<string>();
      const left = (blocks: readonly Block[], all = false): Block[] => {
        const stay = blocks.filter((b, i) => (all && (i === 0 || i === blocks.length - 1)) || random(4) > 0).map((b): Block => {
          if (b.kind === "table") {
            const rows = b.rows.filter((_, i) => i === 0 || random(3) > 0);
            return { ...b, rows: rows.map((r) => ({ cells: r.cells.map((c) => ({ ...c, blocks: left(c.blocks) })) })) };
          }
          if (b.kind === "shape") {
            const { text, ...rest } = b;
            return random(3) === 0 ? rest : { ...b, text: { ...text!, blocks: left(text!.blocks) as Paragraph[] } };
          }
          if (b.kind !== "paragraph" || b.runs.length < 2) return b;
          if (random(3) === 0) return { ...b, runs: b.runs.slice(0, 1) };
          used.add(b.id.replace("p", "n"));
          return b;
        });
        return stay.length > 0 ? stay : [para(`e${++n}`, "")];
      };
      const blocks = left(was.doc.blocks, true);
      const file = reviewed({ ...was.doc, blocks, footnotes: Object.fromEntries([...used].map((id) => [id, left(footnotes[id]!)])) } as Document);
      // Nobody can type in what is in a table in a table.
      const paras = [...blocksIn(was.doc)].filter((b) => b.kind === "paragraph" && tryApplyEdit(was.doc, { type: "insertText", at: { blockId: b.id, offset: 0 }, text: "x" })).map((b) => b.id);
      const ops = some(8, (): Op => {
        const blockId = paras[random(paras.length)]!;
        if (random(4) > 0) return { type: "insertText", at: { blockId, offset: 0 }, text: `<${++n}>` };
        paras.push(`q${++n}`);
        return { type: "splitParagraph", at: { blockId, offset: 0 }, newBlockId: `q${n}` };
      });
      const { doc } = meanwhile(was, file, ops);
      const there = all(doc);
      expect(new Set(there).size, `round ${round}`).toBe(there.length);
      const said = texts(doc).join("\n");
      for (const op of ops) if (op.type === "insertText") expect(said.split(op.text), `round ${round}`).toHaveLength(2);
      const place = new Map(there.map((id, i) => [id, i]));
      const inOrder = (list: readonly Block[]): void => {
        const at = list.flatMap((b) => place.get(b.id) ?? []);
        expect(at, `round ${round}`).toEqual([...at].sort((x, y) => x - y));
      };
      for (const list of [was.doc.blocks, ...Object.values(footnotes)]) inOrder(list);
      for (const b of blocksIn(was.doc)) {
        if (b.kind === "shape") inOrder(b.text!.blocks);
        if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) inOrder(c.blocks);
      }
    }
  });

  it("keeps what a file can't hold beside what is left of what it was beside", () => {
    const now = reviewed(document([para("p", "First"), custom("x0"), para("a", "Alpha and more"), custom("x"), custom("y"), para("b", "Beta and more"), para("q", "Last"), para("r", "Even later")]));
    const without = (...gone: string[]) => {
      const own = reviewed({ ...now.doc, blocks: now.doc.blocks.filter((b) => b.kind !== "custom") });
      const file = reviewed({ ...own.doc, blocks: own.doc.blocks.filter((b) => !gone.includes(b.id)) });
      return ids(read(now, file, asFile(own)).doc.blocks);
    };
    expect(without("r")).toEqual(["p", "x0", "a", "x", "y", "b", "q"]);
    expect(without("a", "b")).toEqual(["p", "x0", "x", "y", "q", "r"]);
    expect(without("p", "a", "b")).toEqual(["x0", "x", "y", "q", "r"]);
    expect(without("b", "q", "r")).toEqual(["p", "x0", "a", "x", "y"]);
  });

  it("carries over suggested changes to blocks and rows, if they are there", () => {
    const was = reviewed(document([para("a", "The first of them"), para("b", "The second one was changed"), table("t", [["c", "one"]], [["d", "two"]]), para("z", "The end of it")]));
    const suggest = (id: string, blockId: string, op: Op): Suggestion => {
      const { inverse } = tryApplyEdit(was.doc, op)!;
      return { id, kind: "structural", anchor: at(blockId, 0, 0), author: ann, createdAt: 1, structural: { op, inverse, blockId } };
    };
    const split = suggest("split", "b2", { type: "splitParagraph", at: { blockId: "b", offset: 10 }, newBlockId: "b2" });
    const row = suggest("row", "t", { type: "insertTableRow", tableId: "t", rowIndex: 1, row: { cells: [{ id: "n", blocks: [para("np", "")] }] } });
    const gone = suggest("gone", "a", { type: "removeBlock", blockId: "a" });
    const ops = (...all: Suggestion[]) => all.map((s) => s.structural!.op);
    const after = (blocks: Block[], ...all: Suggestion[]) => meanwhile(was, reviewed({ ...was.doc, blocks }), ops(...all), all);
    const [a, b, t, z] = was.doc.blocks as [Paragraph, Paragraph, TableBlock, Paragraph];
    const next = after([a, para("b", "The second one was really changed"), t, z], split, row, gone);
    expect(ids(next.doc.blocks)).toEqual(["b", "b2", "t", "z"]);
    expect(next.review.suggestions.map((s) => s.id).sort()).toEqual(["gone", "row", "split"]);
    // The table isn't there any more, and the paragraph was deleted in Word as well.
    const other = after([b, z], row, gone);
    expect(ids(other.doc.blocks)).toEqual(["b", "z"]);
    expect(other.review.suggestions).toEqual([]);
  });

  it("takes thousands of fields and comments in its stride", () => {
    const n = 8000;
    const field = (kind: string) => {
      const all = Array.from({ length: n }, (_, i) => `${kind}${i}`);
      const fields = Object.fromEntries(all.map((id) => [id, { id, name: id, instruction: ` ${id} x `, kind: "custom" }]));
      return reviewed(document([{ ...para("a", ""), runs: all.map((fieldId) => ({ text: "1", style: { ...style, fieldId } as typeof style })) }], { fields }));
    };
    const many = (more: string) => document(Array.from({ length: n }, (_, i) => para(`p${i}`, `word${i} and ${i % 2 ? more : "some more"} ${i}`)));
    const spread = reviewed(many("some more"), { threads: Array.from({ length: n }, (_, i) => talk(`t${i}`, at(`p${i}`, 1, 9), `c${i}`)) });
    const words = (more: string) => document([para("a", Array.from({ length: n }, (_, i) => `word${i}${i % 2 ? more : ""}`).join(" "))]);
    const text = textOfRuns((words("").blocks[0] as Paragraph).runs);
    let from = 0;
    const close = reviewed(words(""), { threads: text.split(" ").map((w, i) => {
      const here = at("a", from, from + w.length);
      from += w.length + 1;
      return talk(`t${i}`, here, "same");
    }) });
    // Each took minutes when everything was held against everything.
    const began = performance.now();
    expect(Object.keys(read(field("AA"), field("BB")).doc.fields!)).toHaveLength(n);
    for (const [now, file] of [[spread, many("any more")], [close, words("!")]] as const) {
      const threads = commentsIn(read(now, reviewed(file)), now, []);
      expect(threads.map((t) => t.anchor.start.blockId)).toEqual(now.review.threads.map((t) => t.anchor.start.blockId));
    }
    expect(performance.now() - began).toBeLessThan(20_000);
  }, 200_000);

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
      const later = read(now, file);
      expect(texts(later.doc)).toEqual(texts(file.doc));
      expect(new Set(all(later.doc)).size).toBe(all(later.doc).length);
      const lengths = new Map([...blocksIn(later.doc)].map((b) => [b.id, b.kind === "paragraph" ? textOfRuns(b.runs).length : 0]));
      const threads = commentsIn(later, now, []);
      expect(threads).toHaveLength(now.review.threads.length);
      for (const { anchor } of threads) for (const p of [anchor.start, anchor.end]) expect(p.offset).toBeLessThanOrEqual(lengths.get(p.blockId) ?? -1);
      // What is typed meanwhile is there afterwards, wherever it was typed, and everything else as in the file.
      const paras = [...blocksIn(now.doc)].filter((b) => b.kind === "paragraph");
      const ops = Array.from({ length: Math.min(3, paras.length) }, (_, i): Op => ({ type: "insertText", at: { blockId: paras[random(paras.length)]!.id, offset: 0 }, text: `<${i}>` }));
      const next = meanwhile(now, file, ops);
      const said = texts(next.doc).join("\n");
      for (let i = 0; i < ops.length; i++) expect(said.split(`<${i}>`)).toHaveLength(2);
      expect(new Set(all(next.doc)).size).toBe(all(next.doc).length);
      const stayed = new Set(all(later.doc));
      expect(texts({ ...next.doc, blocks: next.doc.blocks.filter((b) => stayed.has(b.id)) }).join("\n").replace(/<\d>/g, "").length).toBeGreaterThanOrEqual(texts(later.doc).join("\n").length);
      expect(next.review.threads).toHaveLength(threads.length);
    }
  });
});
