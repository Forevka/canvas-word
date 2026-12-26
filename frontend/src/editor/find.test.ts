import { describe, expect, it } from "vitest";
import { blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type CharStyle, type Document, type FieldDef, type FieldSpec, type Paragraph } from "@cw/shared";
import { findMatches } from "./find";

const p = (id: string, ...texts: (string | [string, Partial<CharStyle>])[]): Paragraph => ({
  kind: "paragraph",
  id,
  revision: 0,
  runs: texts.map((t) => ({ text: typeof t === "string" ? t : t[0], style: { ...DEFAULT_CHAR_STYLE, ...(typeof t === "string" ? {} : t[1]) } })),
  style: DEFAULT_PARA_STYLE,
});
const blank = blankDocument();
const doc: Document = {
  ...blank,
  section: { ...blank.section, header: [p("h", "Annual report, page {page}")], headerFirst: [p("hf", "Report")] },
  blocks: [
    p("a", "The re", ["port", { bold: true }], " and reports"),
    { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [p("cell", "REPORT")] }] }] },
  ],
  footnotes: { f: [p("note", "See the report.")] },
};
const find = (q: string, opts: { matchCase?: boolean; wholeWord?: boolean } = {}, isShown?: (x: Paragraph) => boolean): string[] =>
  findMatches(doc, { q, matchCase: false, wholeWord: false, ...opts }, isShown).map((m) => `${m.blockId}:${m.start}-${m.end}`);

describe("findMatches", () => {
  it("looks across formatting, in tables, headers and notes", () => {
    expect(find("report")).toEqual(["a:4-10", "a:15-21", "cell:0-6", "h:7-13", "hf:0-6", "note:8-14"]);
    expect(find("")).toEqual([]);
  });

  it("finds words beside a line break, but as in Word nothing across it", () => {
    const lines: Document = { ...blank, blocks: [p("a", "Harbour Road\vOslo")] };
    const at = (q: string): number[] => findMatches(lines, { q, matchCase: false, wholeWord: true }).map((m) => m.start);
    expect([at("road"), at("oslo"), at("road oslo"), at("road\voslo")]).toEqual([[8], [13], [], [8]]);
  });

  it("passes over text that is suggested as deleted", () => {
    const struck = (id: string) => (id === "a" ? [{ start: 6, end: 8 }] : id === "cell" ? [{ start: 6, end: 9 }] : []);
    expect(findMatches(doc, { q: "report", matchCase: false, wholeWord: false }, undefined, struck).map((m) => `${m.blockId}:${m.start}`)).toEqual(["a:15", "cell:0", "h:7", "hf:0", "note:8"]);
  });

  it("minds case and whole words when asked", () => {
    expect(find("report", { wholeWord: true })).not.toContain("a:15-21");
    expect(find("REPORT", { matchCase: true })).toEqual(["cell:0-6"]);
  });

  it("leaves out what no page shows, and what a page number is written with", () => {
    expect(find("report", {}, (x) => x.id !== "hf")).not.toContain("hf:0-6");
    expect(find("page")).toEqual(["h:15-19"]);
  });

  it("keeps its place after a letter that is longer in lower case", () => {
    const d = { ...doc, blocks: [p("a", "İstanbul report")], section: blank.section, footnotes: {} };
    expect(findMatches(d, { q: "report", matchCase: false, wholeWord: false })).toEqual([{ blockId: "a", start: 9, end: 15 }]);
  });

  it("reads captions, cross-references and merge fields as they are shown, and gives places in the model", () => {
    const field = (id: string, spec: FieldSpec): FieldDef => ({ id, instruction: "", name: spec.type, kind: "builtin", spec });
    const d: Document = {
      ...blank,
      blocks: [p("a", "Figure ", ["1", { fieldId: "x" }]), p("b", "Figure ", ["1", { fieldId: "y" }], ": A bridge"), p("m", "Dear ", ["«Name»", { fieldId: "z" }])],
      fields: { x: field("x", { type: "SEQ", label: "Figure", start: 11 }), y: field("y", { type: "SEQ", label: "Figure" }), z: field("z", { type: "MERGEFIELD", name: "Name" }) },
    };
    const at = (q: string): unknown => findMatches(d, { q, matchCase: false, wholeWord: false });
    expect(at("figure 1")).toEqual([{ blockId: "a", start: 0, end: 8 }, { blockId: "b", start: 0, end: 8 }]);
    expect(at("12: a")).toEqual([{ blockId: "b", start: 7, end: 11 }]);
    expect(at("bridge")).toEqual([{ blockId: "b", start: 12, end: 18 }]);
    expect(at("«name")).toEqual([{ blockId: "m", start: 5, end: 10 }]);
  });
});
