import { describe, expect, it } from "vitest";
import { applyOp, blankDocument, textOfRuns, type DocSelection, type Document, type Paragraph } from "@cw/shared";
import { autoformat, isOnByDefault, type AutoformatRule } from "./autoformat";
import { insertText, splitParagraph } from "./commands";
import type { Command } from "./state";

/** Types like the editor does: every key goes in, then what follows from it. */
function type(text: string, on: (rule: AutoformatRule) => boolean = isOnByDefault) {
  let doc: Document = blankDocument();
  const id = doc.blocks[0]!.id;
  let selection: DocSelection | null = { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } };
  let before = doc;
  let changes = 0;
  const run = (c: Command): boolean => {
    const t = c({ doc, selection });
    if (!t) return false;
    before = doc;
    doc = t.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    selection = t.selectionAfter;
    return true;
  };
  for (const key of text) {
    const at = selection!.focus;
    run(key === "\n" ? splitParagraph() : insertText(key));
    if (run(autoformat(key, key === "\n" ? at : selection!.focus, on))) changes++;
  }
  const lines = (d: Document): string[] => d.blocks.map((b) => textOfRuns((b as Paragraph).runs));
  return { doc, lines: lines(doc), before: lines(before), changes, paras: doc.blocks as Paragraph[], caret: selection!.focus };
}

describe("autoformat", () => {
  it("turns quotes, dashes and signs into the printed ones", () => {
    expect(type(`"It's" a--b (c) (TM) a->b`).lines).toEqual(["“It’s” a—b © ™ a→b"]);
    expect(type("x --> y").lines).toEqual(["x → y"]);
  });

  it("leaves what was typed as the step before", () => {
    expect(type("say (c)").before).toEqual(["say (c)"]);
    expect(type("- ").before).toEqual(["- "]);
    expect(type("---\n").before).toEqual(["---", ""]);
  });

  it("starts lists, at the number that was typed", () => {
    const bullets = type("* a");
    expect(bullets.lines).toEqual(["a"]);
    expect(bullets.paras[0]!.style.list).toEqual({ listId: "bullets", level: 0 });
    expect(type("1. a").paras[0]!.style.list?.listId).toBe("numbers");
    const three = type("3) a");
    expect(three.doc.lists![three.paras[0]!.style.list!.listId]!.levels[0]).toMatchObject({ start: 3, text: "%1)" });
    expect(type("in 1. b").lines).toEqual(["in 1. b"]);
  });

  it("doesn't go on with the numbers of a list further up", () => {
    const { paras } = type("1. a\n\n1. b");
    expect(paras.map((p) => p.style.list?.listId === "numbers")).toEqual([true, false]);
    expect(paras[1]!.style.list).toBeDefined();
  });

  it("makes a line of three dashes and Enter", () => {
    const { lines, paras, caret } = type("---\nx");
    expect(lines).toEqual(["", "x"]);
    expect(paras.map((p) => !!p.style.borders?.bottom)).toEqual([true, false]);
    expect(caret.blockId).toBe(paras[1]!.id);
    expect(type("-- x").lines).toEqual(["— x"]);
  });

  it("links addresses once the word ends", () => {
    const links = (text: string) => type(text).paras.flatMap((p) => p.runs.filter((r) => r.style.link).map((r) => [r.text, r.style.link]));
    expect(links("see www.example.org, ")).toEqual([["www.example.org", "https://www.example.org"]]);
    expect(links("mail kim@example.org\n")).toEqual([["kim@example.org", "mailto:kim@example.org"]]);
    expect(links("www.example.org")).toEqual([]);
    expect(type("www.example.org x").paras[0]!.runs.at(-1)!.style.link).toBeUndefined();
  });

  it("writes fractions that stand alone", () => {
    expect(type("1/2 cup, 3/4.").lines).toEqual(["½ cup, ¾."]);
    expect(type("1/2/2030 and 11/2 ").lines).toEqual(["1/2/2030 and 11/2 "]);
  });

  it("has headings and ordinals only when asked", () => {
    expect(type("## Plan").lines).toEqual(["## Plan"]);
    expect(type("1st ").paras[0]!.runs).toHaveLength(1);
    const heading = type("## Plan", () => true);
    expect([heading.lines, heading.paras[0]!.style.namedStyle]).toEqual([["Plan"], "Heading2"]);
    expect(type("the 22nd of", () => true).paras[0]!.runs.map((r) => [r.text, r.style.verticalAlign])).toEqual([["the 22", undefined], ["nd", "super"], [" of", undefined]]);
    expect(type("the 21th ", () => true).paras[0]!.runs).toHaveLength(1);
  });

  it("does nothing when everything is off", () => {
    expect(type(`- "a" -> (c) www.example.org 1/2 \n---\n`, () => false).changes).toBe(0);
  });
});
