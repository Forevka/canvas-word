import { describe, expect, it } from "vitest";
import type { Document, Paragraph } from "./model/document";
import type { Op } from "./model/ops";
import { paragraphsOf, textOfRuns } from "./model/text";
import { applyOps, tryApplyEdit } from "./replay";
import { transformBoth, transformEdits } from "./transform";
import { textsKept, textsReplaced } from "./transformRestored";

const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style }], style: {} } as unknown as Paragraph);
const doc = (texts: Record<string, string>): Document => ({ section: {}, blocks: Object.entries(texts).map(([id, text]) => para(id, text)) }) as unknown as Document;
const textOf = (d: Document): string => paragraphsOf(d).map((p) => textOfRuns(p.runs)).join(" / ");

/** `now` as it is after `then` is restored, for everybody, with what somebody did to `now` who didn't know. */
function afterRestore(now: Document, then: Document, theirs: Op[]): Document {
  const replaced = textsReplaced(now, then);
  const restore: Op = { type: "setDocument", doc: then, replaced, kept: textsKept(now, then, replaced) };
  const [late, back] = transformBoth(theirs, [restore], "right");
  const [edits, past] = transformEdits(theirs.map((op) => [op]), [restore], "right");
  expect([edits.flat(), past]).toEqual([late, back]);
  const [here, there] = [applyOps(applyOps(now, [restore]), late), applyOps(applyOps(now, theirs), [...back, ...late])];
  expect(textOf(there)).toBe(textOf(here));
  return here;
}

const erase = (blockId: string, start: number, end: number): Op => ({ type: "deleteRange", blockId, start, end });
const type = (blockId: string, offset: number, text: string): Op => ({ type: "insertText", at: { blockId, offset }, text });

describe("edits from before a version was restored", () => {
  const now = doc({ a: "Later. The NEW first paragraph.", b: "The second one." });
  const then = doc({ a: "The NEW first paragraph.", b: "The second one." });

  it("take no letters from text that is another now", () => {
    expect(textOf(afterRestore(now, then, [erase("a", 11, 15)]))).toBe(textOf(then));
    expect(textOf(afterRestore(now, then, [{ type: "setRuns", blockId: "a", range: { start: 11, end: 15 }, runs: [{ text: "OLD ", style: style as never }] }]))).toBe(textOf(then));
    expect(textOf(afterRestore(now, then, [{ type: "removeBlock", blockId: "a" }]))).toBe(textOf(then));
  });

  it("still count where the text is the same", () => {
    expect(textOf(afterRestore(now, then, [erase("a", 11, 15), erase("b", 4, 11)]))).toBe("The NEW first paragraph. / The one.");
  });

  it("keep what was typed, and only that can be deleted again", () => {
    expect(textOf(afterRestore(now, then, [type("a", 0, "Mine "), erase("a", 1, 9)]))).toBe("MThe NEW first paragraph. / The second one.");
    expect(textOf(afterRestore(now, then, [type("a", 11, "xyz"), erase("a", 12, 13)]))).toBe("The xzNEW first paragraph. / The second one.");
  });

  it.each<[string, string, string, string]>([
    ["behind words that the version doesn't have", "on labels m01 m02 |that people gave", "on labels that people gave", "on labels XY|that people gave"],
    ["before words that came back", "people have |given", "Most of the people have given", "Most of the people have XY|given"],
    ["when it was changed in two places", "on labels m1 |that people gave us really", "On labels that people gave us", "On labels XY|that people gave us"],
    ["inside a word", "mistab|kes were made there", "Then mistakes were made", "Then mistaXY|kes were made"],
    ["behind what stands there instead", "one two| three", "one 2 three", "one 2XY| three"],
    ["at the end", "It ends |", "It is long, and it ends", "It is long, and it endsXY|"],
  ])("put what was typed between the same words: %s", (_what, before, restored, want) => {
    const at = before.indexOf("|");
    const both = [doc({ a: before.replace("|", "") }), doc({ a: restored })] as const;
    // Then more behind it, and one letter too many, which goes again.
    const edits = [type("a", at, "X"), type("a", at + 1, "Y"), type("a", at + 2, "Z"), erase("a", at + 2, at + 3)];
    expect(textOf(afterRestore(...both, edits))).toBe(want.replace("|", ""));
  });

  it("leave paragraphs apart that were joined, unless they had been divided just before", () => {
    const join: Op = { type: "mergeParagraphs", firstBlockId: "a", second: { blockId: "b", offset: 31, length: 15, style: {} as never } };
    expect(textOf(afterRestore(now, then, [join]))).toBe(textOf(then));
    const split: Op = { type: "splitParagraph", at: { blockId: "a", offset: 11 }, newBlockId: "n" };
    expect(textOf(afterRestore(now, then, [split]))).toBe("The  / NEW first paragraph. / The second one.");
    const back = tryApplyEdit(now, split)!.inverse;
    expect(textOf(afterRestore(now, then, [split, back]))).toBe(textOf(then));
  });

  it("bring nothing twice that was taken away and brought back", () => {
    for (const op of [erase("a", 0, 5), { type: "removeBlock", blockId: "a" }, { type: "mergeParagraphs", firstBlockId: "a", second: { blockId: "b", offset: 31, length: 15, style: {} as never } }] as Op[]) {
      const { inverse } = tryApplyEdit(now, op)!;
      const after = afterRestore(now, then, [op, inverse]);
      expect(paragraphsOf(after).map((p) => p.id), op.type).toEqual(["a", "b"]);
      expect(textOf(after), op.type).toBe(textOf(then));
    }
  });

  it("leave every paragraph once and as it was restored, when some were joined and all of that taken back", () => {
    let seed = 5;
    const int = (n: number): number => ((seed = (seed * 48271) % 2147483647) % n);
    const word = (n: number): string => Array.from({ length: n }, () => "abcdefgh"[int(8)]).join("");
    const joined = (before: Document, after: Document, pairs: () => number[]): void => {
      let mine = before;
      const ops: Op[] = [];
      const undo: Op[] = [];
      for (const i of pairs()) {
        const [first, next] = [mine.blocks[i], mine.blocks[i + 1]] as Paragraph[];
        const op: Op = { type: "mergeParagraphs", firstBlockId: first!.id, second: { blockId: next!.id, offset: textOfRuns(first!.runs).length, length: textOfRuns(next!.runs).length, style: next!.style } };
        const { doc, inverse } = tryApplyEdit(mine, op)!;
        mine = doc;
        ops.push(op);
        undo.unshift(inverse);
      }
      const all = (d: Document): string[] => paragraphsOf(d).map((p) => `${p.id}=${textOfRuns(p.runs)}`);
      expect(all(applyOps(mine, undo))).toEqual(all(before));
      expect(all(afterRestore(before, after, [...ops, ...undo])), JSON.stringify([all(before), ops])).toEqual(all(after));
    };
    joined(doc({ a: "bgb", b: "acafbb", c: "", d: "c" }), doc({ a: "bgb", b: "acafbb", c: "bcde", d: "c" }), () => [1, 1, 0]);
    for (let round = 0; round < 3000; round++) {
      const was = ["a", "b", "c", "d"].map((id): [string, string] => [id, int(4) ? word(1 + int(6)) : ""]);
      const is = was.map(([id, text]): [string, string] => [id, int(2) ? text : word(int(6))]);
      joined(doc(Object.fromEntries(was)), doc(Object.fromEntries(is)), () => [int(3), int(2), 0].slice(0, 1 + int(3)));
    }
  });

  it("bring back what they had typed along with it", () => {
    const typed = type("a", 11, "xyz");
    for (const op of [erase("a", 9, 16), { type: "removeBlock", blockId: "a" }] as Op[]) {
      const { inverse } = tryApplyEdit(applyOps(now, [typed]), op)!;
      expect(textOf(afterRestore(now, then, [typed, op])), op.type).toBe(textOf(then));
      expect(textOf(afterRestore(now, then, [typed, op, inverse])), op.type).toBe("The xyzNEW first paragraph. / The second one.");
    }
  });

  it("take no paragraph away that has some of the restored text, though they divided it", () => {
    const split: Op = { type: "splitParagraph", at: { blockId: "a", offset: 11 }, newBlockId: "n" };
    const remove: Op = { type: "removeBlock", blockId: "n" };
    expect(textOf(afterRestore(now, then, [split, type("n", 0, "Mine "), remove]))).toBe("The  / NEW first paragraph. / The second one.");
    const atEnd: Op = { ...split, at: { blockId: "a", offset: 31 } };
    const added = [atEnd, type("n", 0, "Mine")];
    expect(textOf(afterRestore(now, then, [...added, remove]))).toBe(textOf(then));
    const { inverse } = tryApplyEdit(applyOps(now, added), remove)!;
    expect(textOf(afterRestore(now, then, [...added, remove, inverse]))).toBe("The NEW first paragraph. / Mine / The second one.");
  });

  it("never take a letter that isn't their own, and lose none that is, whatever they are", () => {
    let seed = 7;
    const int = (n: number): number => ((seed = (seed * 48271) % 2147483647) % n);
    for (let round = 0; round < 3000; round++) {
      let mine = now;
      const ops: Op[] = [];
      const undo: Op[] = [];
      for (let k = 0; k < 1 + int(6); k++) {
        const all = paragraphsOf(mine);
        const at = int(all.length);
        const { id: blockId, runs } = all[at]!;
        const { length } = textOfRuns(runs);
        const offset = int(length + 1);
        const pick = int(undo.length > 0 ? 6 : 5);
        const next = all[at + 1];
        const op: Op = pick === 5 ? undo.pop()! : pick === 0 ? type(blockId, offset, "#".repeat(1 + int(3)))
          : pick <= 2 ? erase(blockId, offset, Math.min(length, offset + int(8)))
          : pick === 3 || !next ? { type: "splitParagraph", at: { blockId, offset }, newBlockId: `n${round}-${k}` }
          : { type: "mergeParagraphs", firstBlockId: blockId, second: { blockId: next.id, offset: length, length: textOfRuns(next.runs).length, style: next.style } };
        ops.push(op);
        const { doc: after, inverse } = tryApplyEdit(mine, op)!;
        if (pick !== 5) undo.push(inverse);
        mine = after;
      }
      const all = textOf(afterRestore(now, doc({ a: "The NEW first paragraph.", b: "Second." }), ops));
      expect(all.replace(/#| \/ /g, ""), JSON.stringify(ops)).toBe("The NEW first paragraph.Second.");
      expect(all.replace(/[^#]/g, ""), JSON.stringify(ops)).toBe(textOf(mine).replace(/[^#]/g, ""));
    }
  });
});

describe("what a restored version replaces", () => {
  it("is every paragraph that says something else, or wasn't there", () => {
    expect(textsReplaced(doc({ a: "one", b: "two", gone: "x" }), doc({ a: "one", b: "2", c: "three" }))).toEqual(["b", "c"]);
  });
});
