import { describe, expect, it } from "vitest";
import { applyOps, definitionOps, tryApplyEdit, withoutLeftovers, type Document, type Op, type Paragraph } from "./index";

const para = (id: string, runs: [string, object?][], more: object = {}): Paragraph =>
  ({ kind: "paragraph", id, revision: 0, runs: runs.map(([text, style]) => ({ text, style: style ?? {} })), style: {}, ...more }) as unknown as Paragraph;
const field = (id: string, more: object = {}) => ({ id, instruction: ` X ${id} `, name: "X", kind: "custom", ...more });
const full = (): Document => ({
  section: { header: [para("h", [["page", { fieldId: "inHeader" }]])] },
  blocks: [
    para("a", [["Text"], ["1", { footnoteRef: "n" }], ["i", { endnoteRef: "e" }], ["yes", { fieldId: "if" }], ["name", { sdtPath: ["outer", "inner"] }]]),
    para("b", [["Figure 1"]], { style: { tocEntry: { targetId: "", level: 1, tocId: "figures" } }, sdtPath: ["block"] }),
    para("c", [["stays", { fieldId: "kept" }]]),
  ],
  footnotes: { n: [para("np", [["a note with a date", { fieldId: "inNote" }]])], old: [para("op", [["gone"]])] },
  endnotes: { e: [para("ep", [["at the end"]])] },
  fields: { inHeader: field("inHeader"), if: field("if", { spec: { type: "IF", trueRuns: [{ text: "yes", style: { fieldId: "nested" } }] } }), nested: field("nested"), inNote: field("inNote"), kept: field("kept"), lost: field("lost") },
  sdts: { outer: { type: "richText" }, inner: { type: "plainText" }, block: { type: "richText" }, lost: { type: "date" } },
  tocs: { figures: { instruction: " TOC \\c Figure " }, lost: { instruction: " TOC \\c Lost " } },
}) as unknown as Document;
const ids = (d: Document) => Object.fromEntries((["footnotes", "endnotes", "fields", "sdts", "tocs"] as const).map((k) => [k, Object.keys(d[k] ?? {}).sort()]));
/** Apply edits as an editor does, and give what undoes them. */
const edit = (doc: Document, ops: Op[]): { doc: Document; undo: Op[] } => {
  const undo: Op[] = [];
  for (const op of ops) {
    const res = tryApplyEdit(doc, op)!;
    undo.unshift(res.inverse);
    doc = res.doc;
  }
  return { doc, undo };
};

describe("definitions that nothing points to", () => {
  it("are left out, and no others", () => {
    expect(ids(withoutLeftovers(full()))).toEqual({
      footnotes: ["n"], endnotes: ["e"], fields: ["if", "inHeader", "inNote", "kept", "nested"], sdts: ["block", "inner", "outer"], tocs: ["figures"],
    });
    const plain = { section: {}, blocks: [para("a", [["x"]])] } as unknown as Document;
    expect(withoutLeftovers(plain)).toBe(plain);
  });

  it("stay when a suggestion can bring them back", () => {
    const doc = full();
    const inverse: Op = { type: "insertBlock", index: 0, block: para("z", [["x", { footnoteRef: "old" }]]) };
    expect(ids(withoutLeftovers(doc, [{ structural: { inverse } }])).footnotes).toEqual(["n", "old"]);
  });

  it("don't hide behind names that every object has", () => {
    const doc = { ...full(), blocks: [para("a", [["x", { fieldId: "constructor", footnoteRef: "__proto__" }]])] };
    expect(definitionOps({ ...doc, blocks: [] }, doc.blocks)).toEqual([]);
    expect(ids(withoutLeftovers(doc)).footnotes).toEqual([]);
  });
});

describe("an edit that brings text back", () => {
  it.each<[string, Op[]]>([
    ["part of a paragraph", [{ type: "deleteRange", blockId: "a", start: 0, end: 13 }]],
    ["whole paragraphs", [{ type: "removeBlock", blockId: "a" }, { type: "removeBlock", blockId: "b" }]],
    ["new runs in the place of old ones", [{ type: "setRuns", blockId: "a", runs: [{ text: "new", style: {} }] as never }]],
  ])("brings along what it points to: %s", (_what, ops) => {
    const before = full();
    const { doc, undo } = edit(before, ops);
    const change = [...definitionOps(doc, undo), ...undo];
    // Somebody who opened the document in between, and was not told what had been in it.
    const theirs = applyOps(withoutLeftovers(doc), change);
    expect(ids(withoutLeftovers(theirs))).toEqual(ids(withoutLeftovers(before)));
    expect(theirs.footnotes?.n).toEqual(before.footnotes!.n);
    expect(theirs.footnotes).not.toHaveProperty("old");
    // For those who had it all, nothing else changes.
    expect(applyOps(doc, change)).toEqual(applyOps(doc, undo));
  });

  it("leaves alone what is in use elsewhere, since somebody may have changed it", () => {
    const doc = full();
    expect(definitionOps(doc, [{ type: "insertRuns", at: { blockId: "c", offset: 0 }, runs: [{ text: "stays", style: { fieldId: "kept" } }] }])).toEqual([]);
    expect(definitionOps(doc, [{ type: "insertText", at: { blockId: "c", offset: 0 }, text: "x" }, undefined])).toEqual([]);
  });
});
