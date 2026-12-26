import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { letterNames, textOfRuns } from "@cw/shared";
import { DocumentBuilder } from "../builder";
import { runImport } from "../import/docx/pipeline";
import { makeLetters } from "./makeLetters";

const FIELDS = ["Name", "Company"];
const ROWS = Array.from({ length: 3 }, (_, i) => [`Person ${i}`, i === 1 ? "" : `Company ${i}`]);

/** A letter of two pages, with a field in the header. */
const letter = () => {
  const b = DocumentBuilder.create()
    .header((h) => h.paragraph("To ").mergeField("Name"))
    .footer((f) => f.paragraph("Page ").pageField().text(" of ").numPagesField())
    .paragraph("").mergeField("Company")
    .paragraph("Dear ").mergeField("Name").text(",");
  for (let i = 0; i < 40; i++) b.paragraph(`Paragraph ${i} of a letter that goes on for a while, so that it takes more than a page.`);
  return b.build();
};
const pagesOf = (pdf: Uint8Array): number => new TextDecoder("latin1").decode(pdf).match(/\/Type \/Page\b/g)?.length ?? 0;

describe("making the letters", () => {
  it("puts all of them in one Word file", async () => {
    const { bytes } = await makeLetters(letter(), "docx", { fields: FIELDS, rows: ROWS });
    const { doc } = runImport(bytes);
    const texts = doc.blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : []));
    expect(texts.filter((t) => /^(Dear|Company)/.test(t))).toEqual(["Company 0", "Dear Person 0,", "Dear Person 1,", "Company 2", "Dear Person 2,"]);
    expect(texts).not.toContain("");
    const headers = Object.entries(unzipSync(bytes)).filter(([name]) => name.startsWith("word/header")).map(([, xml]) => strFromU8(xml).match(/Person \d/)?.[0]);
    expect(headers.sort()).toEqual(["Person 0", "Person 1", "Person 2"]);
  });

  it("puts all of them in one PDF, and says how far it is", async () => {
    const done: number[] = [];
    const { bytes } = await makeLetters(letter(), "pdf", { fields: FIELDS, rows: ROWS }, { onLetter: (n) => void done.push(n) });
    expect(pagesOf(bytes)).toBe(6);
    expect(done).toEqual([1, 2, 3]);
  });

  it.each(["docx", "pdf"] as const)("makes a %s for each, in a zip", async (format) => {
    const { bytes } = await makeLetters(letter(), format, { fields: FIELDS, rows: ROWS, names: letterNames("Offer {Company}", FIELDS, ROWS, format) });
    const files = unzipSync(bytes);
    expect(Object.keys(files)).toEqual([`Offer Company 0.${format}`, `Offer.${format}`, `Offer Company 2.${format}`]);
    const last = files[`Offer Company 2.${format}`]!;
    if (format === "pdf") expect(pagesOf(last)).toBe(2);
    else expect(runImport(last).doc.blocks.length).toBe(42);
  });

  it("can be stopped", async () => {
    const stop = new Error("stopped");
    await expect(makeLetters(letter(), "pdf", { fields: FIELDS, rows: ROWS }, { onLetter: () => Promise.reject(stop) })).rejects.toBe(stop);
  });

  it("keeps the watermark, columns and page numbers of the letter in each", async () => {
    const letter = DocumentBuilder.create()
      .watermark("DRAFT")
      .footer((f) => f.paragraph("").pageField())
      .paragraph("Dear ").mergeField("Name")
      .sectionBreak({ breakType: "continuous", pageNumberFormat: "roman" })
      .paragraph("In two columns.")
      .sectionBreak({ breakType: "continuous", columns: { count: 2 } })
      .paragraph("Yours.")
      .build();
    letter.section.breakType = "continuous";
    const { doc } = runImport((await makeLetters(letter, "docx", { fields: FIELDS, rows: ROWS })).bytes);
    expect(doc.watermark).toMatchObject({ kind: "text", text: "DRAFT" });
    const sections = [...doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? [b.style.sectionBreak] : [])), { type: doc.section.breakType, props: doc.section }];
    // Every letter begins on a page of its own; its parts follow one another.
    expect(sections.map((s) => s.type)).toEqual(["nextPage", "continuous", "continuous", "nextPage", "continuous", "continuous", "nextPage", "continuous", "continuous"]);
    expect(sections.map((s) => s.props.columns?.count ?? 1)).toEqual([1, 2, 1, 1, 2, 1, 1, 2, 1]);
    expect(sections.map((s) => s.props.pageNumberFormat)).toEqual(["roman", undefined, undefined, "roman", undefined, undefined, "roman", undefined, undefined]);
    expect(pagesOf((await makeLetters(letter, "pdf", { fields: FIELDS, rows: ROWS })).bytes)).toBe(3);
  });

  it("begins a page with every letter, also one that is a single section, and keeps its page numbers", async () => {
    const letter = DocumentBuilder.create().paragraph("Dear ").mergeField("Name").build();
    Object.assign(letter.section, { breakType: "continuous", pageNumberFormat: "Roman" });
    const { doc } = runImport((await makeLetters(letter, "docx", { fields: FIELDS, rows: ROWS })).bytes);
    expect(doc.blocks.map((b) => (b.kind === "paragraph" ? [b.style.sectionBreak?.type, b.style.sectionBreak?.props.pageNumberFormat] : []))).toEqual([["nextPage", "Roman"], ["nextPage", "Roman"], [undefined, undefined]]);
    expect(doc.section).toMatchObject({ pageNumberFormat: "Roman" });
    expect(doc.section.breakType ?? "nextPage").toBe("nextPage");
  });
});
