import { describe, expect, it } from "vitest";
import { applyOp, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, textOfRuns, type Document, type Paragraph, type Run } from "@cw/shared";
import { applyHeading, cycleCase, insertLink, setLinkCmd, splitParagraph, stepFontSize, steppedFontSize } from "./commands";
import type { Command } from "./state";

const run = (text: string, fontSizePx = 16): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, fontSizePx } });
const docOf = (...runs: Run[]): Document =>
  ({ section: {}, stylesheet: defaultStylesheet(), blocks: [{ kind: "paragraph", id: "p", revision: 0, style: { ...DEFAULT_PARA_STYLE }, runs }] }) as unknown as Document;
const selection = (start: number, end: number) => ({ anchor: { blockId: "p", offset: start }, focus: { blockId: "p", offset: end } });
const after = (doc: Document, start: number, end: number, cmd: Command): Document =>
  (cmd({ doc, selection: selection(start, end) })?.ops ?? []).reduce((d, op) => applyOp(d, op).doc, doc);
const para = (doc: Document): Paragraph => doc.blocks[0] as Paragraph;

describe("cycleCase", () => {
  const steps = (text: string, start: number, end: number): string[] => {
    let doc = docOf(run(text));
    return [1, 2, 3].map(() => textOfRuns(para((doc = after(doc, start, end, cycleCase()))).runs));
  };
  it("goes round lowercase, Each Word, ALL", () => {
    expect(steps("a fine day", 0, 10)).toEqual(["A Fine Day", "A FINE DAY", "a fine day"]);
  });
  it("takes the word at a caret, and keeps the caret", () => {
    expect(steps("a fine day", 4, 4)).toEqual(["a Fine day", "a FINE day", "a fine day"]);
    expect(cycleCase()({ doc: docOf(run("a fine day")), selection: selection(4, 4) })!.selectionAfter).toEqual(selection(4, 4));
  });
});

describe("Enter after a heading", () => {
  const split = (name: string, offset: number): Document => {
    const doc = docOf(run("Plan"));
    const heading = after(doc, 0, 0, applyHeading(1));
    return after(name === "heading" ? heading : doc, offset, offset, splitParagraph());
  };
  const styles = (doc: Document) => doc.blocks.map((b) => [(b as Paragraph).style.namedStyle, (b as Paragraph).runs[0]!.style.bold]);
  it("goes on with plain text at its end only", () => {
    expect(styles(split("heading", 4))).toEqual([["Heading1", true], [defaultStylesheet().defaultStyleId, false]]);
    expect(styles(split("heading", 2))).toEqual([["Heading1", true], ["Heading1", true]]);
    expect(styles(split("text", 4))[1]).toEqual([undefined, false]);
  });
  it("does so after a caption", () => {
    const doc = docOf(run("Figure 1"));
    doc.stylesheet!.styles.push({ id: "Caption", name: "caption", char: { italic: true }, para: {} });
    para(doc).style = { ...para(doc).style, namedStyle: "Caption" };
    expect(after(doc, 8, 8, splitParagraph()).blocks.map((b) => (b as Paragraph).style.namedStyle)).toEqual(["Caption", defaultStylesheet().defaultStyleId]);
  });
  it("does so after a numbered chapter that begins a page, without number and page break", () => {
    const heading = after(docOf(run("Plan")), 0, 0, applyHeading(1));
    para(heading).style = { ...para(heading).style, list: { listId: "chapters", level: 0 }, pageBreakBefore: true };
    const [first, next] = after(heading, 4, 4, splitParagraph()).blocks as Paragraph[];
    expect(first!.style).toMatchObject({ list: { listId: "chapters", level: 0 }, pageBreakBefore: true });
    expect([next!.style.namedStyle, next!.style.list, !!next!.style.pageBreakBefore]).toEqual([defaultStylesheet().defaultStyleId, undefined, false]);
    expect((after(heading, 2, 2, splitParagraph()).blocks[1] as Paragraph).style.list).toEqual({ listId: "chapters", level: 0 });
  });
});

describe("font size steps", () => {
  const pt = (from: number, direction: 1 | -1, by: "point" | "preset" = "preset"): number => Math.round((steppedFontSize((from * 4) / 3, direction, by) * 3) / 4);
  it("go to the next of the usual sizes, and by tens above them", () => {
    expect([pt(11, 1), pt(12, 1), pt(13, 1), pt(72, 1), pt(80, 1), pt(5, 1)]).toEqual([12, 14, 14, 80, 90, 6]);
    expect([pt(12, -1), pt(13, -1), pt(90, -1), pt(80, -1), pt(8, -1), pt(1, -1)]).toEqual([11, 12, 80, 72, 7, 1]);
    expect(pt(12, 1, "point")).toBe(13);
  });
  it("keep the sizes in a selection apart", () => {
    const doc = after(docOf(run("small", 16), run("LARGE", 32)), 2, 8, stepFontSize(1, "preset"));
    expect(para(doc).runs.map((r) => [r.text, Math.round(r.style.fontSizePx * 0.75)])).toEqual([["sm", 12], ["all", 14], ["LAR", 26], ["GE", 24]]);
  });
});

describe("applyHeading", () => {
  it("adds the style of a level that the document doesn't have, once", () => {
    const once = after(docOf(run("Title")), 0, 0, applyHeading(3));
    expect(para(once).style.namedStyle).toBe("Heading3");
    expect(once.stylesheet!.styles.find((s) => s.id === "Heading3")).toMatchObject({ name: "Heading 3", basedOn: "Heading2" });
    expect(after(once, 0, 0, applyHeading(3)).stylesheet!.styles).toHaveLength(once.stylesheet!.styles.length);
  });
  it("uses the file's own style, whatever its id", () => {
    const doc = docOf(run("Titel"));
    doc.stylesheet!.styles.push({ id: "berschrift4", name: "heading 4", char: {}, para: {} });
    expect(para(after(doc, 0, 0, applyHeading(4))).style.namedStyle).toBe("berschrift4");
  });
});

describe("links at a caret", () => {
  const link = (text: string, url: string): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, link: url } });
  const links = (doc: Document) => para(doc).runs.map((r) => [r.text, r.style.link ?? null]);
  it("change the whole link the caret is in, and no other", () => {
    const doc = docOf(link("a.b", "x"), run(" and "), link("see c.d/e", "x"), run(" end"));
    expect(links(after(doc, 12, 12, setLinkCmd("y")))).toEqual([["a.b", "x"], [" and ", null], ["see c.d/e", "y"], [" end", null]]);
    expect(links(after(doc, 1, 1, setLinkCmd(null)))[0]).toEqual(["a.b and ", null]);
  });
  it("become text between words", () => {
    const doc = docOf(run("Go to  now"));
    expect(setLinkCmd("u")({ doc: docOf(run("a  b")), selection: selection(2, 2) })).toBeNull();
    expect(links(after(doc, 6, 6, insertLink("example.com", "https://example.com")))).toEqual([["Go to ", null], ["example.com", "https://example.com"], [" now", null]]);
  });
});
