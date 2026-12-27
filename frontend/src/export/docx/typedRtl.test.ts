// Hebrew and Arabic typed in the editor have no w:rtl. Saved, they get it, where the text runs from
// the right, or Word orders it differently from what was seen.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Document, Paragraph, ParaStyle } from "@cw/shared";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { simpleDocx } from "../../import/docx/fixture";
import { writeDocx } from "./writeDocx";

const H = "\u05d0\u05d1\u05d2";
const doc = (text: string, style: Partial<ParaStyle> = {}): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 600, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
  blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...style } }],
});
const runsOf = async (d: Document): Promise<[string, boolean][]> => {
  const xml = strFromU8(unzipSync((await writeDocx(d)).bytes)["word/document.xml"]!);
  return [...xml.matchAll(/<w:r>(.*?)<\/w:r>/g)].map((m) => [/<w:t[^>]*>([^<]*)</.exec(m[1]!)![1]!, m[1]!.includes("<w:rtl/>")]);
};

describe("saving text typed from the right", () => {
  it("marks the Hebrew and the signs within it, not the rest", async () => {
    expect(await runsOf(doc(`one ${H} ${H}, 12 two`))).toEqual([["one ", false], [`${H} ${H}, 12`, true], [" two", false]]);
  });

  it("marks the signs of a paragraph from the right, not its numbers and Latin words", async () => {
    expect(await runsOf(doc(`${H} abc 12.`, { direction: "rtl" }))).toEqual([[`${H} `, true], ["abc 12", false], [".", true]]);
    expect(await runsOf(doc(`${H} 12-34 ${H}`, { direction: "rtl" }))).toEqual([[`${H} 12-34 ${H}`, true]]);
  });

  it("leaves text without such letters in one run", async () => {
    expect(await runsOf(doc("one (two) 12.", { direction: "rtl" }))).toEqual([["one (two) 12.", false]]);
  });

  it("is the same when saved, opened and saved again", async () => {
    const first = await writeDocx(doc(`one ${H} ${H}, 12 two ${H}.`, { direction: "rtl" }));
    const opened = runImport(first.bytes).doc;
    const again = runImport((await writeDocx(opened)).bytes).doc;
    const runs = (d: Document) => (d.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.rtl]);
    expect(runs(again)).toEqual(runs(opened));
    expect(runs(opened).map(([t]) => t).join("")).toBe(`one ${H} ${H}, 12 two ${H}.`);
  });

  it.each(["{page}", "{pages}", "{page:roman}"])("keeps %s of a footer from the right a field", async (token) => {
    const d = doc("body");
    d.section.footer = [{ ...(doc(`${H} ${token}`, { direction: "rtl" }).blocks[0] as Paragraph), id: "f" }];
    const files = unzipSync((await writeDocx(d)).bytes);
    const footer = strFromU8(files[Object.keys(files).find((name) => /word\/footer\d*\.xml$/.test(name))!]!);
    expect(footer).toContain("fldChar");
    expect(footer).not.toContain("{");
  });

  it("gives a date and a fraction after Hebrew the Hebrew language, without which Word turns them round", async () => {
    const xml = strFromU8(unzipSync((await writeDocx(doc(`${H} 28/8/2026 ${H} 3/4`, { direction: "rtl" }))).bytes)["word/document.xml"]!);
    const hebrew = [...xml.matchAll(/<w:r>(.*?)<\/w:r>/g)].filter((m) => m[1]!.includes('w:bidi="he-IL"'));
    expect(hebrew.map((m) => />([^<]*)<\/w:t>/.exec(m[1]!)![1])).toEqual(["28/8/2026", "3/4"]);
    expect(hebrew.every((m) => m[1]!.includes("<w:rtl/>"))).toBe(true);
  });

  it("leaves a date after Arabic unmarked", async () => {
    expect(await runsOf(doc("\u0632\u0627\u062f 28/8/2026", { direction: "rtl" }))).toEqual([["\u0632\u0627\u062f ", true], ["28/8/2026", false]]);
  });

  it("adds nothing to a Word file that has none", async () => {
    const { doc: opened } = runImport(simpleDocx(`<w:p><w:r><w:t>one ${H}, two</w:t></w:r></w:p>`));
    expect(await runsOf(opened)).toEqual([[`one ${H}, two`, false]]);
  });
});
