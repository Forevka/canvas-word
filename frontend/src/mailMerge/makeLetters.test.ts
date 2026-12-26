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
});
