// Every pair of concurrent ops, applied in either order, must give the same document.
// Sequences are transformed pair by pair, so one inconsistent pair would tear apart
// the edits that follow it.
import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Document, Paragraph, TableBlock } from "./model/document";
import { applyOp, type Op, type SectionGeometry } from "./model/ops";
import type { NamedStyle } from "./model/stylesheet";
import { applyOps } from "./replay";
import { completeOp } from "./shareOps";
import type { DocPosition } from "./model/position";
import { mapPositionThrough, transformBoth } from "./transform";

const S: CharStyle = { fontFamily: "G", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const SETUP: SectionGeometry = {
  pageWidthPx: 5, pageHeightPx: 6, marginPx: { top: 1, right: 1, bottom: 1, left: 1 }, columns: { count: 2, gapPx: 3 }, pageNumberStart: null, pageNumberFormat: null,
  headerDistancePx: null, footerDistancePx: null, pageColorHex: null, pageBorders: null, breakType: null, lineNumbering: null,
};
const doc = (): Document =>
  ({
    section: applyOp({ section: {} } as Document, { type: "setSectionProps", geometry: SETUP }).doc.section,
    blocks: [
      para("p", "abcd"),
      para("q", "efgh"),
      para("r", "ijkl"),
      { kind: "table", id: "t", revision: 0, rows: [0, 1, 2].map((r) => ({ cells: [{ id: `c${r}`, blocks: [para(`cell${r}`, `row${r}`)] }] })) },
      { ...para("end", "mnop"), style: { ...P, sectionBreak: { type: "nextPage", props: { pageWidthPx: 5, pageNumberStart: 3 } } } },
    ],
    bookmarks: { mine: { start: at("p", 1), end: at("p", 3) }, _Ref1: { start: at("q", 0), end: at("q", 2) }, _Ref2: { start: at("q", 0), end: at("q", 4), whole: true } },
    tocInstruction: "TOC", tocs: { figures: { instruction: "figures" } },
    stylesheet: { defaultStyleId: "Normal", styles: [named("Normal"), named("Quote"), named("Note")] },
  }) as unknown as Document;
const named = (id: string, name = id): NamedStyle => ({ id, name, char: {}, para: {} });
const at = (blockId: string, offset: number): DocPosition => ({ blockId, offset });

/** Every op worth telling apart on that document. `who` keeps new ids distinct. */
function ops(who: string): Op[] {
  const out: Op[] = [];
  for (const b of ["p", "q"]) {
    for (const o of [0, 2, 4]) {
      out.push({ type: "insertText", at: { blockId: b, offset: o }, text: who });
      if (o > 0) out.push({ type: "insertText", at: { blockId: b, offset: o }, text: who, continues: true });
      out.push({ type: "splitParagraph", at: { blockId: b, offset: o }, newBlockId: `${who}-${b}${o}` });
      for (const e of [2, 3, 4]) if (e > o) out.push({ type: "deleteRange", blockId: b, start: o, end: e });
    }
    const text = b === "p" ? "abcd" : "efgh";
    out.push({ type: "setRuns", blockId: b, runs: [{ text: text.slice(0, 3), style: { ...S, color: who } }, { text: text.slice(3), style: S }] });
    out.push({ type: "setRuns", blockId: b, runs: [{ text: text.slice(1, 3), style: { ...S, color: who } }], range: { start: 1, end: 3 } });
    for (const text of [`${who}${who}${who}`, ""]) out.push({ type: "setRuns", blockId: b, runs: text ? [{ text, style: S }] : [], range: { start: 2, end: 3 } }); // a note's number
    out.push({ type: "setRuns", blockId: b, runs: [{ text: text.slice(2), style: { ...S, color: who } }], range: { start: 2, end: 4 } });
    out.push({ type: "mergeParagraphs", firstBlockId: b });
    out.push({ type: "removeBlock", blockId: b });
    out.push({ type: "setParaStyle", blockId: b, patch: { align: who === "X" ? "right" : "center", ...(who === "X" ? { lineHeight: 2 } : { spaceAfterPx: 3 }) } });
  }
  out.push({ type: "setParaStyle", blockId: "p", patch: { sectionBreak: { type: "continuous", props: { pageWidthPx: who === "X" ? 1 : 2 } }, align: "right" } });
  const setup = (props: object, type = "nextPage"): Op => ({ type: "setParaStyle", blockId: "end", patch: { sectionBreak: { type, props } as never } });
  const wide = who === "X" ? { pageWidthPx: 9, pageNumberStart: 3, columns: null } : { pageWidthPx: 8, pageNumberStart: 3, headerDistancePx: 4 };
  out.push(setup(wide), setup({ pageWidthPx: 5 }, who === "X" ? "continuous" : "oddPage"), { type: "setParaStyle", blockId: "end", patch: { sectionBreak: undefined } });
  out.push({ type: "splitParagraph", at: at("end", 2), newBlockId: `${who}-end` }, { type: "removeBlock", blockId: "end" });
  out.push({ type: "setWatermark", watermark: { kind: "text", text: who, fontFamily: "G", color: "#c0c0c0" } });
  for (const index of [0, 1, 2]) {
    out.push({ type: "insertBlock", index, block: para(`${who}-b${index}`, who) });
    out.push({ type: "insertBlock", index, block: para("moved", "same") });
    out.push({ type: "insertBlock", index, block: { ...para("entry", index === 0 ? "same" : who), style: { ...P, tocEntry: { targetId: "p", level: 1 } } } });
    out.push({ type: "insertTableRow", tableId: "t", rowIndex: index, row: { cells: [{ id: `${who}-c`, blocks: [para(`${who}-cp`, who)] }] } as never });
    out.push({ type: "removeTableRow", tableId: "t", rowIndex: index });
    out.push({ type: "setRowHeight", tableId: "t", rowIndex: index, height: { value: who === "X" ? 1 : 2, rule: "atLeast" } as never });
  }
  for (const name of ["mine", "_Ref1", "_Ref2"]) {
    out.push({ type: "setBookmark", name, range: null });
    out.push({ type: "setBookmark", name, range: name === "_Ref2" ? { start: at("p", 0), end: at("p", 4), whole: true } : { start: at("p", 0), end: at("p", who === "X" ? 2 : 4) } });
  }
  for (const instruction of [who, null]) {
    out.push({ type: "setTocInstruction", instruction }, { type: "setWordGoal", words: instruction === null ? null : who.charCodeAt(0) });
    for (const tocId of ["figures", "new"]) out.push({ type: "setTocList", tocId, instruction });
  }
  for (const id of ["Quote", "New", `New${who}`]) {
    out.push({ type: "setStyle", id, style: named(id, who) }, { type: "setStyle", id, style: null }, { type: "setStyle", id, style: null, unused: true });
  }
  // Not "Quote": one that is taken away as unused is gone for whoever starts to use it just then.
  out.push({ type: "setDefaultStyle", id: who === "X" ? "Normal" : "Note" });
  // All of them, as an older editor sends them.
  out.push({ type: "setStylesheet", stylesheet: { defaultStyleId: "Normal", styles: [named("Normal"), named("Quote", who), named(`New${who}`)] } });
  const page = (over: object): Op => ({ type: "setSectionProps", geometry: { ...SETUP, ...over } });
  const last = page(who === "X" ? { pageWidthPx: 9, columns: null } : { pageWidthPx: 8, headerDistancePx: 4 });
  out.push(last, page({ pageNumberStart: who === "X" ? 7 : null }), page({}));
  // Editors from before 0.14 don't say what they change in a section.
  return [...out.map((op) => completeOp(doc(), op)), setup(wide), last];
}

/** Adjacent runs that look the same are the same text; where the seam is, is not content, and
 *  neither is the look of a paragraph without text. */
const show = (blocks: Block[]): string =>
  blocks
    .map((b) =>
      b.kind === "paragraph"
        ? `${b.id}[${b.style.align},${b.style.lineHeight},${b.style.spaceAfterPx}${b.style.sectionBreak ? ` §${b.style.sectionBreak.type}${JSON.stringify(Object.entries(b.style.sectionBreak.props).sort())}` : ""}]"${b.runs.filter((r) => r.text !== "").map((r) => (r.style.color === "#000" ? r.text : `<${r.style.color}:${r.text}>`)).join("")}"`
        : `${b.id}{${(b as TableBlock).rows.map((r) => `${JSON.stringify(r.props ?? null)}${r.cells.map((c) => show(c.blocks)).join("|")}`).join(" / ")}}`,
    )
    .join(" ");

/** Where a block lands when others are added or removed around it is a known
 *  approximation: insertBlock carries an index, and only another insertBlock tells
 *  how to shift it. The order can differ; the content may not. */
const orderMayDiffer = (a: Op, b: Op): boolean =>
  [a, b].some((o) => o.type === "insertBlock") && [a, b].some((o) => ["splitParagraph", "mergeParagraphs", "removeBlock"].includes(o.type));

/** What a document has besides its text, with the bookmarks that `ops` set. The others move
 *  with the text, and where text goes in at the edge of what is deleted, the end of a
 *  bookmark is before it or after it, as the order has it. So does a visible bookmark whose
 *  paragraph is removed. All have the same order in the end: that of the log. */
const showRest = ({ section, tocInstruction, tocs, wordGoal, bookmarks, stylesheet }: Document, ops: Op[]): string =>
  JSON.stringify([
    Object.entries(section).sort(([a], [b]) => (a < b ? -1 : 1)),
    stylesheet!.defaultStyleId, stylesheet!.styles.map((s) => `${s.id} by ${s.name}`).sort(),
    tocInstruction, wordGoal, Object.entries(tocs ?? {}).sort(([a], [b]) => (a < b ? -1 : 1)),
    Object.entries(bookmarks ?? {})
      .filter(([name]) => ops.some((o) => o.type === "setBookmark" && o.name === name) && (name.startsWith("_") || !ops.some((o) => o.type === "removeBlock")))
      .map(([name, r]) => (r.whole ? `${name} all of ${r.start.blockId}` : `${name} ${r.start.blockId}:${r.start.offset}-${r.end.blockId}:${r.end.offset}`)).sort(),
  ]);

const describeOp = (op: Op): string => JSON.stringify(op).slice(0, 160);

describe("transform consistency", () => {
  const as = ops("X");
  const bs = ops("Y");
  it(`${as.length * bs.length} pairs give the same document in either order`, () => {
    const bad: string[] = [];
    for (const a of as) {
      for (const b of bs) {
        const [a2, b2] = transformBoth([a], [b], "right");
        const viaB = applyOps(applyOps(doc(), [b]), a2);
        const viaA = applyOps(applyOps(doc(), [a]), b2);
        let [l, r] = [viaB, viaA].map((d) => show(d.blocks) + ("watermark" in d ? ` ~${JSON.stringify(d.watermark)}` : "")) as [string, string];
        if (orderMayDiffer(a, b)) [l, r] = [l, r].map((s) => s.split(" ").sort().join(" ")) as [string, string];
        [l, r] = [l + showRest(viaB, [a, b]), r + showRest(viaA, [a, b])];
        if (l !== r) bad.push(`a=${describeOp(a)}\nb=${describeOp(b)}\n  b,a': ${l}\n  a,b': ${r}`);
      }
    }
    expect(bad.length, `${bad.length} inconsistent pairs, e.g.\n${bad.slice(0, Number(process.env.SHOW ?? 3)).join("\n")}`).toBe(0);
  });

  it("a page that is moved has what others do on it, in either order", () => {
    const placeOf = (id: string): number => doc().blocks.findIndex((b) => b.id === id);
    const move = (ids: string[], index: number): Op[] => [
      ...[...ids].reverse().map((blockId): Op => ({ type: "removeBlock", blockId, moved: true, index: placeOf(blockId) })),
      ...ids.map((id, k): Op => ({ type: "insertBlock", index: index + k, block: doc().blocks[placeOf(id)]!, moved: true })),
    ];
    const moves = [move(["p", "q"], 1), move(["p", "q"], 2), move(["q"], 0), move(["r", "t"], 0), move(["t"], 1), move(["p"], 3)];
    const inCell: Op = { type: "insertText", at: at("cell1", 0), text: "Y" };
    const bad: string[] = [];
    for (const a of moves) {
      for (const b of [...bs.map((op) => [op]), ...moves, [inCell]]) {
        for (const side of ["left", "right"] as const) {
          const [a2, b2] = transformBoth(a, b, side);
          const viaB = applyOps(applyOps(doc(), b), a2);
          const viaA = applyOps(applyOps(doc(), a), b2);
          const inOrder = moves.includes(b); // of two moves, each knows what the other did to its place
          const [l, r] = [viaB, viaA].map((d) => (inOrder ? show(d.blocks) : show(d.blocks).split(" ").sort().join(" ")) + showRest(d, b)) as [string, string];
          const ids = viaB.blocks.map((x) => x.id);
          // Alone, the edit leaves the same text in the document as with the move.
          const alone = show(applyOps(doc(), b).blocks).split(" ").sort().join(" ");
          if (l !== r || new Set(ids).size !== ids.length || show(viaB.blocks).split(" ").sort().join(" ") !== alone) bad.push(`a=${JSON.stringify(a.map((o) => (o.type === "removeBlock" ? o.blockId : "")))} b=${describeOp(b[0]!)} ${side}\n  b,a': ${l}\n  a,b': ${r}`);
        }
      }
    }
    expect(bad.length, `${bad.length} bad pairs, e.g.\n${bad.slice(0, 3).join("\n")}`).toBe(0);
  });

  it("moves a stored position exactly as applying the op would", () => {
    for (const op of as) {
      const removed = op.type === "removeBlock" ? op.blockId : null;
      for (const blockId of ["p", "q"]) {
        if (blockId === removed) continue; // applying knows a neighbour to fall back to
        for (const offset of [0, 1, 2, 3, 4]) {
          const pos = { blockId, offset };
          expect(mapPositionThrough(pos, [op]), describeOp(op)).toEqual(applyOp(doc(), op).mapPosition(pos));
        }
      }
    }
  });

  it("no pair loses or repeats typed text", () => {
    for (const a of as) {
      if (a.type !== "insertText") continue;
      for (const b of bs) {
        const [a2] = transformBoth([a], [b], "right");
        const text = show(applyOps(applyOps(doc(), [b]), a2).blocks);
        const gone = b.type === "removeBlock" && b.blockId === a.at.blockId;
        expect((text.match(/X/g) ?? []).length, `${describeOp(a)} after ${describeOp(b)}: ${text}`).toBe(gone ? 0 : 1);
      }
    }
  });
});


describe("merge", () => {
  const nested = (): Document => {
    const d = doc();
    (d.blocks[1] as Paragraph).sdtPath = ["control"];
    return d;
  };
  it("is reversed exactly, also when something came in between", () => {
    const merge = completeOp(nested(), { type: "mergeParagraphs", firstBlockId: "p" });
    const between = applyOps(nested(), [{ type: "insertBlock", index: 1, block: para("new", "N") }, { type: "insertBlock", index: 2, block: para("new2", "N") }]);
    const done = applyOp(between, merge);
    expect(done.doc.blocks.map((b) => b.id)).toEqual(["p", "new", "new2", "r", "t", "end"]);
    const back = applyOp(done.doc, done.inverse).doc;
    const plain = (d: Document): unknown => JSON.parse(JSON.stringify(d, (k, v: unknown) => (k === "revision" ? undefined : v)));
    expect(plain(back)).toEqual(plain(between));
  });
  it("keeps the second paragraph's content control when a concurrent edit takes it back out", () => {
    const merge = completeOp(nested(), { type: "mergeParagraphs", firstBlockId: "p" });
    const [remove] = transformBoth([{ type: "removeBlock", blockId: "p" }], [merge], "right");
    const q = applyOps(applyOps(nested(), [merge]), remove).blocks.find((b) => b.id === "q") as Paragraph;
    expect(q.sdtPath).toEqual(["control"]);
  });
});

describe("table rows", () => {
  it("an only row stays, but the first row of an empty table can be undone", () => {
    const row = { cells: [{ id: "c", blocks: [para("cp", "x")] }] } as never;
    const empty = { ...doc(), blocks: [{ kind: "table", id: "t", revision: 0, rows: [] } as unknown as Block] };
    const added = applyOp(empty, { type: "insertTableRow", tableId: "t", rowIndex: 0, row });
    expect(() => applyOp(added.doc, { type: "removeTableRow", tableId: "t", rowIndex: 0 })).toThrow("needs a row");
    expect((applyOp(added.doc, added.inverse).doc.blocks[0] as TableBlock).rows).toEqual([]);
  });
});
