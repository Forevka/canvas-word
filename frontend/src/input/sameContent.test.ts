import { describe, expect, it } from "vitest";
import type { Document } from "../../../shared/src/model/document";
import { contentBetween } from "./sameContent";

const P = (id: string, text: string, more = {}) => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: {}, ...more }] });
const doc = (...blocks: unknown[]) => ({ section: {}, blocks, footnotes: { n1: [P("fp", "note")] } }) as unknown as Document;

describe("what is between two blocks", () => {
  const was = contentBetween(doc(P("x", "before"), P("a", "one"), P("b", "two")), "a", "b");

  it("is the same when somebody writes elsewhere, also in a note of another place", () => {
    expect(contentBetween(doc(P("x", "before this"), P("new", ""), P("a", "one"), P("b", "two"), P("z", "")), "a", "b")).toBe(was);
    expect(contentBetween({ ...doc(P("a", "one"), P("b", "two")), footnotes: {} }, "a", "b")).toBe(was);
  });
  it("is another with a picture, a look or words that came in", () => {
    for (const d of [doc(P("a", "one"), { kind: "image", id: "i" }, P("b", "two")), doc(P("a", "one", { style: { bold: true } }), P("b", "two")), doc(P("a", "one"), P("b", "twos"))]) expect(contentBetween(d, "a", "b")).not.toBe(was);
  });
  it("finds a cell, a note, and says when there is nothing", () => {
    const table = (text: string) => doc({ kind: "table", id: "t", rows: [{ cells: [{ blocks: [P("c", text)] }] }] });
    expect(contentBetween(table("1"), "c", "c")).not.toBe(contentBetween(table("2"), "c", "c"));
    expect(contentBetween(doc(), "fp", "fp")).toContain("note");
    expect(contentBetween(doc(), "gone", "gone")).toBeNull();
    const withNote = (text: string) => ({ ...doc(P("a", "x", { footnoteRef: "n1" })), footnotes: { n1: [P("fp", text)] } }) as unknown as Document;
    expect(contentBetween(withNote("one"), "a", "a")).not.toBe(contentBetween(withNote("two"), "a", "a"));
  });
});
