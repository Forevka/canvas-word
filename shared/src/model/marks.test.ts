// What people type beside the number of a note, a formula or a symbol is text of its own.
import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, Paragraph, Run } from "./document";
import { blankDocument } from "./blank";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./defaults";
import { partMarks } from "./marks";
import type { Op } from "./ops";
import { textOfRuns, typingStyleAt } from "./text";
import { deserializeDocument, serializeDocument } from "../persist/serialize";
import { applyOps } from "../replay";
import { transformOps } from "../transform";

const S: CharStyle = { ...DEFAULT_CHAR_STYLE, fontFamily: "Georgia" };
const FOOTNOTE: CharStyle = { ...S, verticalAlign: "super", footnoteRef: "a" };
const OTHER: CharStyle = { ...S, verticalAlign: "super", footnoteRef: "b" };
const ENDNOTE: CharStyle = { ...S, verticalAlign: "super", endnoteRef: "e" };
const FORMULA: CharStyle = { ...S, equation: { root: { type: "row", children: [] }, display: false } as never };
const SYMBOL: CharStyle = { ...S, fontFamily: "Wingdings, sans-serif", symbol: { font: "Wingdings", char: "F0E0" } };

const para = (id: string, ...runs: [string, CharStyle?][]): Paragraph => ({ kind: "paragraph", id, revision: 0, style: DEFAULT_PARA_STYLE, runs: runs.map(([text, style = S]) => ({ text, style })) });
const doc = (...blocks: Block[]): Document => ({ ...blankDocument(), blocks });
const kind = (s: CharStyle): string => (s.footnoteRef ? `note ${s.footnoteRef}` : s.endnoteRef ? `note ${s.endnoteRef}` : s.equation ? "formula" : s.symbol ? "symbol" : "");
/** Text, with the marks in brackets. */
const show = (runs: Run[]): string => runs.map((r) => (kind(r.style) ? `[${r.text}: ${kind(r.style)}]` : r.text)).join("");
const shown = (d: Document): string => d.blocks.map((b) => show((b as Paragraph).runs)).join(" / ");
const typed = (offset: number, text: string, style?: CharStyle): Op => ({ type: "insertText", at: { blockId: "p", offset }, text, ...(style ? { style } : {}) });

describe("text typed beside a mark", () => {
  it.each<[string, CharStyle, string]>([["footnote", FOOTNOTE, "1"], ["endnote", ENDNOTE, "1"], ["formula", FORMULA, "\ufffc"], ["symbol", SYMBOL, "\uf0e0"]])("isn't part of it: %s", (_, style, text) => {
    const at = doc(para("p", ["Text"], [text, style], ["."]));
    const mark = `[${text}: ${kind(style)}]`;
    for (const given of [undefined, { ...style, bold: true }]) {
      const after = applyOps(at, [typed(5, " a", given), typed(7, "b", given)]);
      expect(shown(after)).toBe(`Text${mark} ab.`);
      const { bold, ...rest } = (after.blocks[0] as Paragraph).runs[2]!.style;
      expect([rest, bold]).toEqual([(({ bold: _, ...s }) => s)(S), given !== undefined]);
    }
    expect(typingStyleAt((at.blocks[0] as Paragraph).runs, 5)).toEqual(S);
    // At the start of a paragraph the style is that of what follows.
    expect(shown(applyOps(doc(para("p", [text, style], ["."])), [typed(0, "So")]))).toBe(`So${mark}.`);
  });

  it("isn't part of it when somebody else puts the mark there at the same time", () => {
    const start = doc(para("p", ["Text"]));
    const note = [typed(4, "1", FOOTNOTE)];
    expect(shown(applyOps(applyOps(start, note), transformOps([typed(4, " and"), typed(8, " more")], note, "right")))).toBe("Text[1: note a] and more");
  });

  it("has the size, the height and the style of the text around, not those of the number", () => {
    const mark: CharStyle = { ...FOOTNOTE, fontSizePx: 11, positionPx: 3, charStyleId: "FootnoteReference" };
    const after = applyOps(doc(para("p", ["Text"], ["1", mark])), [typed(5, "a")]);
    expect((after.blocks[0] as Paragraph).runs[2]!.style).toEqual(S);
  });

  it("leaves a new mark a mark, also right after another", () => {
    expect(shown(applyOps(doc(para("p", ["Text"], ["1", FOOTNOTE])), [typed(5, "2", OTHER), typed(6, "1", ENDNOTE)]))).toBe("Text[1: note a][2: note b][1: note e]");
  });

  it("keeps nothing of the mark in a paragraph begun after it, or emptied of it", () => {
    const at = doc(para("p", ["Text"], ["1", { ...FOOTNOTE, fontSizePx: 11 }]));
    const split = applyOps(at, [{ type: "splitParagraph", at: { blockId: "p", offset: 5 }, newBlockId: "q" }]);
    expect((split.blocks[1] as Paragraph).runs).toEqual([{ text: "", style: S }]);
    const emptied = applyOps(doc(para("p", ["1", FOOTNOTE])), [{ type: "deleteRange", blockId: "p", start: 0, end: 1 }]);
    expect((emptied.blocks[0] as Paragraph).runs).toEqual([{ text: "", style: S }]);
    // An editor from before has the mark's style there still.
    const typedThere: Op = { type: "insertText", at: { blockId: "q", offset: 0 }, text: "b", style: FOOTNOTE };
    expect(shown(applyOps(split, [typedThere]))).toBe("Text[1: note a] / b");
  });
});

describe("the number of a note", () => {
  const start = doc(para("p", ["Text"], ["9", FOOTNOTE], [" more"]));
  const renumber: Op = { type: "setRuns", blockId: "p", runs: [{ text: "10", style: FOOTNOTE }], range: { start: 4, end: 5 } };
  const both = (theirs: Op[], ours: Op[] = [renumber]): string[] => [
    shown(applyOps(applyOps(start, ours), transformOps(theirs, ours, "right"))),
    shown(applyOps(applyOps(start, theirs), transformOps(ours, theirs, "right"))),
  ];

  it("can get longer while somebody types after it, before it, or deletes", () => {
    expect(both([typed(5, "!"), typed(6, "!")])).toEqual(["Text[10: note a]!! more", "Text[10: note a]!! more"]);
    expect(both([typed(4, "!")])).toEqual(["Text![10: note a] more", "Text![10: note a] more"]);
    expect(both([{ type: "deleteRange", blockId: "p", start: 5, end: 8 }])).toEqual(["Text[10: note a]re", "Text[10: note a]re"]);
    expect(both([{ type: "splitParagraph", at: { blockId: "p", offset: 5 }, newBlockId: "q" }])).toEqual(["Text[10: note a] /  more", "Text[10: note a] /  more"]);
  });

  it("goes with its note, and nothing else does", () => {
    const remove: Op = { type: "setRuns", blockId: "p", runs: [], range: { start: 4, end: 5 } };
    expect(both([typed(5, "!")], [remove])).toEqual(["Text! more", "Text! more"]);
    expect(both([renumber], [remove])).toEqual(["Text more", "Text more"]);
  });
});

describe("an editor from before", () => {
  // It has "1 and" as one run, and sends that.
  const start = doc(para("p", ["Text"], ["1", FOOTNOTE], [" and"]));
  const p = (d: Document): string => shown(applyOps(start, []).blocks === d.blocks ? start : d);

  it("makes no text part of a mark by restyling it", () => {
    const runs = [{ text: "Text", style: S }, { text: "1", style: FOOTNOTE }, { text: " and", style: { ...FOOTNOTE, bold: true } }];
    for (const op of [{ runs }, { runs: runs.slice(2), range: { start: 5, end: 9 } }]) {
      const after = applyOps(start, [{ type: "setRuns", blockId: "p", ...op }]);
      expect(p(after)).toBe("Text[1: note a] and");
      expect((after.blocks[0] as Paragraph).runs.at(-1)!.style).toEqual({ ...S, bold: true });
    }
  });

  it("makes no text part of a mark by undoing", () => {
    const put = (offset: number, text: string): Op => ({ type: "insertRuns", at: { blockId: "p", offset }, runs: [{ text, style: FOOTNOTE }] });
    expect(p(applyOps(start, [put(9, " more")]))).toBe("Text[1: note a] and more");
    expect(p(applyOps(start, [put(5, " or")]))).toBe("Text[1: note a] or and");
    expect(p(applyOps(start, [{ type: "deleteRange", blockId: "p", start: 4, end: 9 }, put(4, "1 and")]))).toBe("Text[1: note a] and");
  });
});

describe("a document that has text in its marks", () => {
  const parted = (...runs: [string, CharStyle?][]): string => shown(partMarks(doc(para("p", ...runs))));

  it.each<[string, [string, CharStyle?][], string]>([
    ["after a number", [["A"], ["1 and more", FOOTNOTE], ["."]], "A[1: note a] and more."],
    ["before it", [["So 1", FOOTNOTE]], "So [1: note a]"],
    ["with some of it in bold", [["A"], ["1 and", FOOTNOTE], [" more", { ...FOOTNOTE, bold: true }], [" 3", FOOTNOTE]], "A[1: note a] and more 3"],
    ["beginning with figures", [["A"], ["12026 was", FOOTNOTE], ["2", OTHER], ["1 3", ENDNOTE]], "A[1: note a]2026 was[2: note b][1: note e] 3"],
    ["being figures", [["A"], ["12026", FOOTNOTE]], "A[1: note a]2026"],
    ["of a note whose number was deleted", [["A"], [" and more", FOOTNOTE]], "A and more"],
    ["after a formula", [["A"], ["\ufffc and", FORMULA]], "A[\ufffc: formula] and"],
    ["after a symbol", [["A"], ["\uf0e0\uf0e0 and", SYMBOL]], "A[\uf0e0\uf0e0: symbol] and"],
    ["that is empty", [["", FOOTNOTE]], ""],
  ])("gets it apart: %s", (_, runs, expected) => expect(parted(...runs)).toBe(expected));

  it.each<[string, [string, CharStyle?][]]>([
    ["numbers", [["A"], ["1", FOOTNOTE], ["2", OTHER], [" b"], ["1", ENDNOTE]]],
    ["a number that isn't the one it should be", [["A"], ["12", FOOTNOTE]]],
    ["a number with a digit in bold", [["A"], ["1", FOOTNOTE], ["2", { ...FOOTNOTE, bold: true }]]],
    ["a sign instead of a number", [["A"], ["*", FOOTNOTE], ["iv", ENDNOTE]]],
    ["a formula and symbols", [["\ufffc", FORMULA], ["\uf0e0\uf0e0", SYMBOL], ["\u2612", SYMBOL]]],
  ])("is left as it is with %s", (_, runs) => {
    const d = doc(para("p", ...runs));
    expect(partMarks(d)).toBe(d);
  });

  it("does so everywhere, and changes no text and no offsets", () => {
    const inside = (id: string): Paragraph => para(id, ["x"], ["\uf0e0 here", SYMBOL]);
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [para("cell", ["A"], ["1 one", FOOTNOTE])] }], height: { value: 9, rule: "exact" } }] } as unknown as Block;
    const d: Document = {
      ...doc(table, { ...para("p", ["B"], ["2 two", OTHER]), style: { ...DEFAULT_PARA_STYLE, sectionBreak: { type: "nextPage", props: { header: [inside("before")] } } } }),
      footnotes: { a: [inside("note")], b: [para("other", ["plain"])] },
    };
    d.section = { ...d.section, header: [inside("header")] };
    const snapshot = serializeDocument(d);
    const before = JSON.stringify(snapshot);
    const now = deserializeDocument(snapshot);
    expect(JSON.stringify(snapshot)).toBe(before);
    const texts = (v: unknown): string[] => {
      const out: string[] = [];
      JSON.stringify(v, (_k, o: { runs?: Run[] }) => (o?.runs && out.push(textOfRuns(o.runs)), o));
      return out;
    };
    expect(texts(now)).toEqual(texts(d));
    const marks: string[] = [];
    JSON.stringify(now, (_k, o: Run) => (o?.style && typeof o.text === "string" && kind(o.style) && marks.push(o.text), o));
    expect(marks.sort()).toEqual(["1", "2", "\uf0e0", "\uf0e0", "\uf0e0"]);
    expect((now.blocks[0] as unknown as { rows: unknown[] }).rows[0]).toMatchObject({ height: { value: 9 } });
    expect(partMarks(now)).toBe(now);
  });

  it("is opened when something in it isn't as it should be", () => {
    const broken = doc(para("p", ["1 and", FOOTNOTE]), { kind: "table", id: "t" } as never);
    expect(partMarks(broken)).toBe(broken);
  });
});
