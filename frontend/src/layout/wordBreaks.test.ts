// Where a line may end within a word: the rule is Word's (compared with Word 365), here in lines of
// 30 letters of the same width.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import type { Block, CharStyle, Paragraph } from "@cw/shared";
import { createLayoutEngine, type LayoutEngineOptions } from "./engine";

const CHAR: CharStyle = { fontFamily: "Courier New", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
type Piece = string | [string, Partial<CharStyle>];
const bold = (text: string): Piece => [text, { bold: true }];

const para = (pieces: Piece[]): Paragraph => ({
  kind: "paragraph", id: "p", revision: 0,
  style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
  runs: pieces.map((piece) => (typeof piece === "string" ? { text: piece, style: CHAR } : { text: piece[0], style: { ...CHAR, ...piece[1] } })),
});

/** The lines of a paragraph, where a letter is 8 px wide. */
function lines(pieces: Piece[], { options, before = [], width = 244 }: { options?: LayoutEngineOptions; before?: Block[]; width?: number } = {}): string[] {
  const doc = {
    section: { pageWidthPx: width + 20, pageHeightPx: 1056, marginPx: { top: 10, right: 10, bottom: 10, left: 10 } },
    blocks: [...before, para(pieces)], footnotes: { n: [{ ...para(["a note"]), id: "note" }] },
  };
  const placed = createLayoutEngine(undefined, options).layout(doc).pages[0]!.blocks.filter((b) => b.blockId === "p");
  return placed.flatMap((b) => b.lines.map((l) => l.fragments.map((f, i) => {
    const last = l.fragments[i - 1];
    return (last && f.x > last.x + last.width + 0.5 ? " " : "") + f.text;
  }).join("").trim()));
}

const START = "aaaa bbbb cccc dddd eeee"; // 24 letters, and room for five more after a space

describe("a line doesn't end between the runs of a word", () => {
  it.each<[string, Piece[], string[]]>([
    ["a part in bold", ["Auth", bold("or5"), " next"], [START, "Author5 next"]],
    ["a closing bracket in bold", ["fffff", bold(")"), " next"], [START, "fffff) next"]],
    ["a full stop in bold", ["fffff", bold("."), " next"], [START, "fffff. next"]],
    ["a word in brackets", ["(", bold("word"), ") next"], [START, "(word) next"]],
    ["a comma after a number set high", ["abcd", ["12", { verticalAlign: "super" }], ", next"], [START, "abcd12, next"]],
    ["an amount", ["1", bold("\u20ac"), "23456 next"], [START, "1\u20ac23456 next"]],
    ["a non-breaking space", ["ab\u00a0", bold("cdef"), " next"], [START, "ab\u00a0cdef next"]],
    ["a non-breaking hyphen", ["ab\u2011", bold("cdef"), " next"], [START, "ab\u2011cdef next"]],
    ["a soft hyphen", ["ab\u00ad", bold("cdef"), " next"], [START, "abcdef next"]],
    ["the number of a note", ["abcde", ["1", { footnoteRef: "n" }], " next"], [START, "abcde1 next"]],
    ["two runs that look the same", ["Auth", "or5 next"], [START, "Author5 next"]],
    ["a field before text", [["2026", { fieldId: "f" }], "abc next"], [START, "2026abc next"]],
    ["a field after text", ["abc", ["2026", { fieldId: "f" }], " next"], [START, "abc2026 next"]],
    ["a field after another", [["abc", { fieldId: "f" }], ["2026", { fieldId: "g" }], ". next"], [START, "abc2026. next"]],
    ["a link", [["example", { link: "https://example.org" }], ". next"], [START, "example. next"]],
    ["small capitals", [["Abcdefg", { smallCaps: true }], " next"], [START, "ABCDEFG next"]],
  ])("%s", (_, pieces, expected) => {
    expect(lines([`${START} `, ...pieces])).toEqual(expected);
  });

  it.each<[string, Piece[], string[]]>([
    ["after a hyphen", ["abc-", bold("def"), " next"], [`${START} abc-`, "def next"]],
    ["after a dash", ["ab", bold("\u2014cdef"), " next"], [`${START} ab\u2014`, "cdef next"]],
    ["in Chinese and Japanese", ["\u65e5\u672c", bold("\u8a9e\u65e5\u672c\u8a9e"), " next"], [`${START} \u65e5\u672c\u8a9e\u65e5\u672c`, "\u8a9e next"]],
    ["in Japanese, with a full stop kept to its word", ["\u65e5\u672c\u8a9e\u65e5\u672c", bold("\u3002\u8a9e"), " next"], [`${START} \u65e5\u672c\u8a9e\u65e5`, "\u672c\u3002\u8a9e next"]],
    ["between Latin and Japanese", ["ab\u65e5", bold("cdef"), " next"], [`${START} ab\u65e5`, "cdef next"]],
  ])("it may do so %s", (_, pieces, expected) => {
    expect(lines([`${START} `, ...pieces])).toEqual(expected);
  });

  it("cuts only a word that is wider than the line", () => {
    const letters = "abcdefghijklmnopqrstuvwxyz";
    expect(lines(["aa ", letters, bold(letters), " next"])).toEqual(["aa", `${letters}abcd`, "efghijklmnopqrstuvwxyz next"]);
  });

  it("holds for text whose letters come from several fonts", () => {
    expect(lines([`${START} `, "abc\u05d0\u05d1\u05d2\u05d3 next"], { options: { hebrewFallback: "Hebrew" } })[0]).toBe(START);
  });

  it("holds beside a picture and after a tab", () => {
    const picture: Block = { kind: "image", id: "i", revision: 0, src: "x", widthPx: 134, heightPx: 60, align: "left", wrap: "square" };
    expect(lines(["aaaa bbb Auth", bold("or5"), " next"], { before: [picture] }).slice(0, 2)).toEqual(["aaaa bbb", "Author5 next"]);
    expect(lines(["a\tbbbb cccc dddd eeee f Auth", bold("or5"), " next"])).toEqual(["abbbb cccc dddd eeee f", "Author5 next"].map((l) => l.replace("ab", "a b")));
  });
});

describe("a line doesn't end within a word", () => {
  it.each(["and/orxy", "abc?def", "abc=def", "abc&def", "abc(def)", "abc\u2026def", "abc\u2022def", "ab\u2011cdef", "a.b/cdef"])("%s", (word) => {
    expect(lines([`${START} ${word} next`])).toEqual([START, `${word} next`]);
  });

  it.each([["abc-", "def"], ["a-b-", "cdef"], ["ab\u2013", "cdef"], ["ab\u2014", "cdef"], ["ab\u2010", "cdef"], ["2026-", "01"]])("but after the dash in %s%s", (before, after) => {
    expect(lines([`${START} ${before}${after} next`])).toEqual([`${START} ${before}`, `${after} next`]);
  });
});
