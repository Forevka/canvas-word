// Dates and lengths as the person's own country writes them.
import { applyOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, formatFieldDate, type Document } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { insertFieldCmd } from "../editor/commands";
import type { EditorState } from "../editor/state";
import { writeDocx } from "../export/docx/writeDocx";
import { describe, expect, it } from "vitest";
import { dateForms } from "./dateForms";
import { parseLength, unitOfLocale } from "./units";

const DAY = new Date(2026, 11, 27, 12);
const written = (locale: string): string[] => dateForms(locale).map((format) => formatFieldDate(DAY, format, locale));

describe("dates", () => {
  it.each([
    ["en-GB", "27 December 2026", "27/12/2026"],
    ["en-US", "December 27, 2026", "12/27/2026"],
    ["de-DE", "27. Dezember 2026", "27.12.2026"],
    ["uk-UA", "27 \u0433\u0440\u0443\u0434\u043d\u044f 2026\u202f\u0440.", "27.12.2026"],
    ["ja-JP", "2026\u5e7412\u670827\u65e5", "2026/12/27"],
  ])("of %s", (locale, long, short) => {
    expect(written(locale).slice(0, 2)).toEqual([long, short]);
  });
});

describe("lengths", () => {
  it("are in centimetres unless the country uses inches", () => {
    expect(["en-US", "en", "en-LR", "my-MM", "en-GB", "de-DE", "uk"].map(unitOfLocale)).toEqual(["in", "in", "in", "in", "cm", "cm", "cm"]);
  });

  it("are understood with their unit, or else in the one shown", () => {
    const px = (typed: string) => parseLength(typed, "cm");
    expect([px("2.54"), px("2,54 cm"), px("25.4mm"), px('1"'), px("1 in")].map((v) => Math.round(v!))).toEqual([96, 96, 96, 96, 96]);
    expect([px(""), px("wide"), px("2 pt")]).toEqual([undefined, undefined, undefined]);
  });
});

describe("an inserted date in a Word file", () => {
  it("is a DATE field with its picture, in the language it was chosen in", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text: "", style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE }],
    };
    const at = { blockId: "p", offset: 0 };
    const made = insertFieldCmd({ type: "DATE", format: dateForms("de-DE")[0]! }, undefined, "de-DE")({ doc, selection: { anchor: at, focus: at }, pendingStyle: null } as unknown as EditorState)!;
    const xml = strFromU8(unzipSync((await writeDocx(applyOps(doc, made.ops))).bytes)["word/document.xml"]!);
    expect(xml).toContain('DATE \\@ "d. MMMM yyyy"');
    expect(xml).toContain('w:val="de-DE"');
  });
});
