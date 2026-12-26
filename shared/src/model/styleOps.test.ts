// Two people who format, or make styles, in one document, and one of them undoes.
import { describe, expect, it } from "vitest";
import { completeOp } from "../shareOps";
import { transformOps } from "../transform";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./defaults";
import type { CharStyle, Document, Paragraph } from "./document";
import { applyOp, applyStylePatchToRuns, type Op } from "./ops";
import { shareStyles } from "./styleOps";
import { defaultStylesheet, type NamedStyle, type Stylesheet } from "./stylesheet";

const para = (id: string, text: string, namedStyle?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...(namedStyle ? { namedStyle } : {}) },
});
const start: Document = { section: {} as Document["section"], stylesheet: defaultStylesheet(), blocks: [para("a", "one two three"), para("b", "four")] };
/** What an editor does with what a command gives: the new document, what is sent, and how to undo it. */
const edit = (doc: Document, ...raw: Op[]): { doc: Document; sent: Op[]; undo: Op[] } => {
  const [sent, undo]: [Op[], Op[]] = [[], []];
  for (const r of raw) for (const part of shareStyles(doc, r, true)) {
    const op = completeOp(doc, part);
    const res = applyOp(doc, op);
    doc = res.doc;
    sent.push(op);
    undo.unshift(res.inverse);
  }
  return { doc, sent, undo };
};
const then = (doc: Document, ops: Op[]): Document => ops.reduce((d, op) => applyOp(d, op).doc, doc);
const restyle = (doc: Document, from: number, to: number, patch: Partial<CharStyle>): Op => {
  const { runs } = doc.blocks[0] as Paragraph;
  return { type: "setRuns", blockId: "a", runs: applyStylePatchToRuns(runs, from, to, patch) };
};
const look = (doc: Document): string => (doc.blocks[0] as Paragraph).runs.map((r) => `${r.text}${r.style.bold ? "*" : ""}${r.style.italic ? "/" : ""}`).join("|");
const own = (doc: Document): string[] => doc.stylesheet!.styles.map((s) => s.name).slice(defaultStylesheet().styles.length);
const style = (id: string, more: Partial<NamedStyle> = {}): NamedStyle => ({ id, name: id, type: "paragraph", char: {}, para: {}, ...more });
const adding = (doc: Document, ...styles: NamedStyle[]): Op => ({ type: "setStylesheet", stylesheet: { ...doc.stylesheet!, styles: [...doc.stylesheet!.styles, ...styles] } });
const use = (blockId: string, namedStyle: string): Op => ({ type: "setParaStyle", blockId, patch: { namedStyle } });

describe("two formats in one paragraph", () => {
  const anna = edit(start, restyle(start, 0, 3, { bold: true }));
  it("both stay when made at once, in either order", () => {
    const ben = edit(start, restyle(start, 8, 13, { italic: true }));
    expect(look(then(anna.doc, transformOps(ben.sent, anna.sent, "right")))).toBe("one*| two |three/");
    expect(look(then(ben.doc, transformOps(anna.sent, ben.sent, "right")))).toBe("one*| two |three/");
  });
  it("undoing one leaves the other", () => {
    const ben = edit(anna.doc, restyle(anna.doc, 8, 13, { italic: true }));
    expect(look(then(ben.doc, transformOps(anna.undo, ben.sent, "right")))).toBe("one two |three/");
  });
  it("text typed right behind takes the format in either order, unless it brings its own", () => {
    const typed: Op = { type: "insertText", at: { blockId: "a", offset: 3 }, text: "!" };
    expect(look(then(start, [typed, ...transformOps(anna.sent, [typed], "right")]))).toBe("one!*| two three");
    const plain: Op = { ...typed, style: DEFAULT_CHAR_STYLE };
    expect(look(then(start, [plain, ...transformOps(anna.sent, [plain], "right")]))).toBe("one*|! two three");
  });
  it("writes all of it where a character style would get lost at the seam", () => {
    const runs = (last: Partial<CharStyle>) => [{ text: "one", style: { ...DEFAULT_CHAR_STYLE, charStyleId: "Term" } }, { text: " two ", style: DEFAULT_CHAR_STYLE }, { text: "three", style: { ...DEFAULT_CHAR_STYLE, ...last } }];
    const styled = then(start, [{ type: "setRuns", blockId: "a", runs: runs({}) }]);
    expect((edit(styled, { type: "setRuns", blockId: "a", runs: runs({ italic: true }) }).doc.blocks[0] as Paragraph).runs).toEqual(runs({ italic: true }));
  });
  it("sends nothing of a format that changes nothing", () => {
    expect(edit(start, restyle(start, 0, 13, { bold: false })).sent).toMatchObject([{ runs: [], range: { start: 0, end: 0 } }]);
  });
});

describe("styles", () => {
  it("two made at once both stay, and undoing one leaves the other", () => {
    const [anna, ben] = [edit(start, adding(start, style("Anna"))), edit(start, adding(start, style("Ben")))];
    expect(anna.sent).toEqual([{ type: "setStyle", id: "Anna", style: style("Anna") }]);
    const both = then(anna.doc, transformOps(ben.sent, anna.sent, "right"));
    expect(own(both)).toEqual(["Anna", "Ben"]);
    expect(own(then(both, transformOps(anna.undo, ben.sent, "right")))).toEqual(["Ben"]);
  });
  it("one that both bring stays as long as somebody uses it", () => {
    const [anna, ben] = ["a", "b"].map((p) => edit(start, adding(start, style("Caption")), use(p, "Caption"))) as [ReturnType<typeof edit>, ReturnType<typeof edit>];
    const both = then(anna.doc, transformOps(ben.sent, anna.sent, "right"));
    const undone = then(both, transformOps(anna.undo, ben.sent, "right"));
    expect([own(undone), (undone.blocks[0] as Paragraph).style.namedStyle]).toEqual([["Caption"], undefined]);
    expect(own(then(undone, ben.undo))).toEqual([]);
  });
  it("one that a list of sources or another style needs counts as used", () => {
    const { doc, undo } = edit(start, adding(start, style("Bibliography"), style("Base")));
    const list = { kind: "custom", id: "l", revision: 0, customType: "wordcanvas:bibliography", data: {} } as const;
    const used = edit(doc, { type: "insertBlock", index: 0, block: list }, adding(doc, style("Child", { basedOn: "Base" }))).doc;
    expect(own(then(used, undo))).toEqual(["Bibliography", "Base", "Child"]);
  });
  it("changing, taking away and choosing the default are undone exactly", () => {
    const sheet: Stylesheet = { ...start.stylesheet!, defaultStyleId: "Heading1", styles: start.stylesheet!.styles.slice(1).map((s) => (s.id === "Heading2" ? { ...s, name: "Other" } : s)) };
    const { doc, sent, undo } = edit(start, { type: "setStylesheet", stylesheet: sheet });
    expect(sent.map((op) => op.type)).toEqual(["setStyle", "setDefaultStyle", "setStyle"]);
    expect(doc.stylesheet).toEqual(sheet);
    expect(then(doc, undo)).toEqual(start);
    const { doc: fewer, undo: back } = edit(start, { type: "setStylesheet", stylesheet: { ...start.stylesheet!, styles: start.stylesheet!.styles.slice(-2) } });
    expect(fewer.stylesheet!.styles).toHaveLength(2);
    expect(then(fewer, back)).toEqual(start);
  });
  it("a document without any has the default ones", () => {
    const { stylesheet: _, ...bare } = start;
    expect(edit(bare, { type: "setStylesheet", stylesheet: { ...defaultStylesheet(), styles: [...defaultStylesheet().styles, style("Anna")] } }).sent).toHaveLength(1);
  });
  it("an older server gets all of them", () => {
    const { doc, undo } = edit(start, adding(start, style("Anna")));
    const [op] = shareStyles(doc, undo[0]!, false);
    expect(op).toEqual({ type: "setStylesheet", stylesheet: start.stylesheet });
    expect(shareStyles(start, adding(start, style("Anna")), false)).toEqual([adding(start, style("Anna"))]);
  });
});
