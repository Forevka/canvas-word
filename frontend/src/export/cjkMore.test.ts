// The second CJK font: fetched only for text with a character that the small one lacks,
// and then it draws it, in the PDF too.
import { readFile } from "node:fs/promises";
import type { Document, Paragraph } from "@cw/shared";
import * as fontkit from "fontkit";
import { beforeAll, describe, expect, it } from "vitest";
import { charactersOf, lacksCjk } from "../fonts/cjkMore";
import { runImport } from "../import/docx/pipeline";
import { CJK_FONT_FILE, CJK_MORE_FONT_FILE } from "../fonts/clones";
import { cjkMoreFor } from "./exportDocument";
import { renderPdf } from "./pdf/renderPdf";
import { resolveFont } from "./shared/fontRegistry";
import { installMeasureHost } from "./shared/measureHost";

beforeAll(() => installMeasureHost());

const CJK = { cjk: { cjkFallback: "NotoSansSC" } };

const bytesOf = async (file: string): Promise<Uint8Array> => new Uint8Array(await readFile(new URL(`./shared/fonts/${file}`, import.meta.url)));
const docOf = (text: string): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 600, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
  blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text, style: { fontFamily: "Calibri", fontSizePx: 20, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" } }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }],
});
const loaded = (): boolean => !resolveFont("NotoSansSCMore", false, false).substituted;

/** In the small font, in the second only, and in neither. */
const [COMMON, MORE, RARE] = ["中文かな", "鑫龍驅學読", "\u9f98"];

describe("the second CJK font", () => {
  it("reads which characters a font has, as fontkit does", async () => {
    for (const file of [CJK_FONT_FILE, CJK_MORE_FONT_FILE]) {
      const bytes = await bytesOf(file);
      const there = (fontkit.create(Buffer.from(bytes)) as fontkit.Font).characterSet.filter((c) => c < 0xffff);
      const read = charactersOf(bytes);
      expect(there.filter((c) => !read.has(c))).toEqual([]);
      expect([...read].filter((c) => c < 0xffff).length).toBe(there.length);
    }
  });

  it("is wanted for what the small one lacks, wherever it stands", async () => {
    const has = charactersOf(await bytesOf(CJK_FONT_FILE));
    const lacks = (value: unknown) => lacksCjk(value, (c) => has.has(c));
    expect(lacks(docOf(`${COMMON} abc`))).toBe(false);
    for (const c of MORE) expect(lacks([{ rows: [{ text: `a${c}` }] }]), c).toBe(true);
  });

  it("looks at what is drawn, and at nothing that is only kept", () => {
    const lacks = (value: unknown) => lacksCjk(value, () => false);
    expect(lacks({ blocks: [], parts: [{ text: MORE }] })).toBe(false);
    expect(lacks({ kind: "custom", customType: "list", data: { parts: [MORE] } })).toBe(true);
    expect(lacks({ kind: "custom", customType: "docx:object", data: { label: "Chart", xml: MORE } })).toBe(false);
    expect(lacks("\ufe41")).toBe(true);
  });

  it("is sent to the worker only for text that needs it", async () => {
    const bundled = { [CJK_FONT_FILE]: await bytesOf(CJK_FONT_FILE) };
    expect(await cjkMoreFor(bundled, [docOf(COMMON)])).toEqual({});
  });

  it("is not loaded for a document without such characters", async () => {
    await renderPdf(docOf(`${COMMON} and English`), CJK);
    expect(loaded()).toBe(false);
  });

  it.each(["real-word-basic", "real-word-chapter-headers"])("is not loaded for a Word file with Latin text, whatever its theme names: %s", async (name) => {
    const { doc } = runImport(new Uint8Array(await readFile(new URL(`../import/docx/__fixtures__/${name}.docx`, import.meta.url))));
    expect(doc.parts?.some((part) => part.path.includes("theme"))).toBe(true);
    expect(await cjkMoreFor({ [CJK_FONT_FILE]: await bytesOf(CJK_FONT_FILE) }, [doc])).toEqual({});
    await renderPdf(doc, CJK);
    expect(loaded()).toBe(false);
  });

  it("is not loaded for the name of a font", async () => {
    const doc = docOf("English");
    const paragraph = doc.blocks[0] as Paragraph;
    paragraph.runs[0]!.style.fontFamilyEastAsia = MORE;
    expect(await cjkMoreFor({ [CJK_FONT_FILE]: await bytesOf(CJK_FONT_FILE) }, [doc])).toEqual({});
  });

  it("draws them in the PDF, and what neither font has is still warned about", async () => {
    const { bytes, warnings } = await renderPdf(docOf(COMMON + MORE), CJK);
    expect(loaded()).toBe(true);
    expect(warnings).toEqual([]);
    expect(Buffer.from(bytes).toString("latin1")).toContain("NotoSansSCMore");
    expect((await renderPdf(docOf(RARE), CJK)).warnings.map((w) => w.code)).toEqual(["character-missing"]);
  });

  it("has no Korean, and says so", async () => {
    const { warnings } = await renderPdf(docOf("\ud55c\uae00"), CJK);
    expect(warnings).toEqual([expect.objectContaining({ code: "character-missing" })]);
  });
});
