import { describe, expect, it } from "vitest";
import { applyOp, blankDocument, blockById, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type CharStyle, type Document, type Paragraph } from "@cw/shared";
import { proofingOf, setProofing } from "./proofing";

const p = (id: string, ...runs: [string, Partial<CharStyle>?][]): Paragraph => ({
  kind: "paragraph",
  id,
  revision: 0,
  runs: runs.map(([text, style]) => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...style } })),
  style: DEFAULT_PARA_STYLE,
});
/** Changes the text from one offset of the first paragraph to one of the last. */
const run = (paras: Paragraph[], from: number, to: number, change: Parameters<typeof setProofing>[1]): Document | null => {
  const doc: Document = { ...blankDocument(), blocks: paras };
  const ranges = paras.map((para, i) => ({ para, start: i === 0 ? from : 0, end: i === paras.length - 1 ? to : 99 }));
  const tr = setProofing(ranges, change)({ doc, selection: null, cellSelection: null, pendingStyle: null });
  return tr && tr.ops.reduce<Document>((d, op) => applyOp(d, op).doc, doc);
};
const styles = (d: Document, id: string): unknown[] => blockById(d, id)!.runs.map((r) => [r.text, r.style.lang, r.style.noProof]);

describe("language and spellcheck of the text", () => {
  it("sets the language of the selection, and keeps those for other scripts", () => {
    const paras = [p("a", ["one two", { lang: { val: "en-US", eastAsia: "ja-JP" } }]), p("b", ["three"])];
    const d = run(paras, 4, 5, { language: "de-DE" })!;
    expect(styles(d, "a")).toEqual([["one ", { val: "en-US", eastAsia: "ja-JP" }, undefined], ["two", { val: "de-DE", eastAsia: "ja-JP" }, undefined]]);
    expect(styles(d, "b")).toEqual([["three", { val: "de-DE" }, undefined]]);
    expect(styles(run(paras, 4, 5, { language: "he-IL" })!, "b")).toEqual([["three", { bidi: "he-IL" }, undefined]]);
  });

  it("keeps text out of spellcheck, and changes nothing twice", () => {
    expect(styles(run([p("a", ["one"], [" two", { bold: true }])], 0, 7, { noProof: true })!, "a")).toEqual([["one", undefined, true], [" two", undefined, true]]);
    expect(run([p("a", ["one", { noProof: true }])], 0, 3, { noProof: true })).toBeNull();
    expect(run([p("a", [""])], 0, 0, { noProof: true })).toBeNull();
  });

  it("says what there is, and when it differs", () => {
    const s = (...runs: [string, Partial<CharStyle>?][]) => proofingOf([{ para: p("a", ...runs), start: 0, end: 99 }]);
    expect(s(["one", { lang: { val: "fr-FR" } }])).toEqual({ language: "fr-FR", noProof: false });
    expect(s(["one", { lang: { val: "fr-FR" } }], ["two", { noProof: true }])).toEqual({ language: null, noProof: null });
    expect(s(["one"])).toEqual({ language: undefined, noProof: false });
    expect(s(["שלום", { lang: { val: "en-US", bidi: "he-IL" } }])).toEqual({ language: "he-IL", noProof: false });
  });
});
