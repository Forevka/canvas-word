import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { combineLetters, compareDocuments, DEFAULT_CHAR_STYLE, fillDocument, mergeFieldsOf, resolveReferences, textOfRuns, type Block, type Document, type Paragraph } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import { installMeasureHost } from "../shared/measureHost";
import { writeDocx } from "./writeDocx";

const part = (bytes: Uint8Array, name: string): string => strFromU8(unzipSync(bytes)[`word/${name}`]!);
const texts = (blocks: readonly Block[] | undefined): string[] => (blocks ?? []).flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : []));
const instructions = (doc: Document): string[] => Object.values(doc.fields ?? {}).map((f) => f.instruction.trim());

const IF = ["{ MERGEFIELD Title }", "=", "", "Hello { MERGEFIELD First_Name }", "Dear { MERGEFIELD Title }"] as const;

function letter(): Document {
  return DocumentBuilder.create()
    .header((h) => h.paragraph("To ").mergeField("Company"))
    .footer((f) => f.paragraph("Page ").pageField().text(" of ").numPagesField())
    .paragraph("Dear ").mergeField("First Name", { style: { bold: true } }).text(",").footnote((n) => n.paragraph("Known as ").mergeField("First Name"))
    .paragraph().ifField(...IF)
    .build();
}

/** A file of Word's, with `body` as what is in it. */
function fromWord(body: string): Document {
  const files = unzipSync(writeDocx({ ...letter(), footnotes: {} }).bytes);
  const xml = strFromU8(files["word/document.xml"]!);
  files["word/document.xml"] = strToU8(xml.replace(/(<w:body>).*?(<w:sectPr)/s, `$1${body}$2`));
  return runImport(zipSync(files)).doc;
}
const r = (inner: string): string => `<w:r>${inner}</w:r>`;
const mark = (type: string): string => r(`<w:fldChar w:fldCharType="${type}"/>`);
const instr = (text: string): string => r(`<w:instrText xml:space="preserve">${text}</w:instrText>`);

describe("merge fields in a .docx", () => {
  it("are fields of Word's, also in headers, notes and conditions", () => {
    const { bytes } = writeDocx(letter());
    const body = part(bytes, "document.xml");
    expect(body).toMatch(/ MERGEFIELD First_Name \\\* MERGEFORMAT <\/w:instrText><\/w:r><w:r>(?:(?!<w:r>).)*<w:fldChar w:fldCharType="separate"\/><\/w:r>/);
    expect(body).toContain("«First Name»");
    expect(part(bytes, "header1.xml")).toContain(" MERGEFIELD Company ");
    expect(part(bytes, "footnotes.xml")).toContain(" MERGEFIELD First_Name ");
    // The condition has the fields inside it, not their names as text.
    expect(body).not.toContain("{");
    expect(body.match(/<w:instrText[^>]*> MERGEFIELD Title <\/w:instrText>/g)).toHaveLength(2);
  });

  it("come back as they were", () => {
    const doc = letter();
    const back = runImport(writeDocx(doc).bytes).doc;
    expect(instructions(back).sort()).toEqual(instructions(doc).filter((x) => !/PAGE/.test(x)).sort());
    expect(mergeFieldsOf(back).names.sort()).toEqual(["Company", "First_Name", "Title"]);
    const filled = fillDocument(back, ["First Name", "Company", "Title"], ["Ada", "Fjord Tools", "Ms"]);
    expect([texts(filled.section.header), texts(filled.blocks), texts(Object.values(filled.footnotes!)[0])]).toEqual([["To Fjord Tools"], ["Dear Ada,1", "Dear Ms"], [" Known as Ada"]]);
    expect(texts(filled.section.footer)).toEqual(["Page {page} of {pages}"]);
  });

  it("are read from what Word writes", () => {
    const doc = fromWord(
      `<w:p>${r("<w:t>A </w:t>")}<w:fldSimple w:instr=" MERGEFIELD Town ">${r("<w:rPr><w:b/></w:rPr><w:t>«Town»</w:t>")}</w:fldSimple></w:p>` +
        `<w:p>${mark("begin")}${instr(" MERGE")}${instr('FIELD "Post code" ')}${mark("end")}</w:p>` +
        // Word leaves in a condition what its fields said last.
        `<w:p>${mark("begin")}${instr(" IF ")}${mark("begin")}${instr(" MERGEFIELD Town ")}${mark("separate")}${r("<w:t>Oslo</w:t>")}${mark("end")}${instr(' = "Oslo" "home" "away" ')}${mark("separate")}${r("<w:t>home</w:t>")}${mark("end")}</w:p>` +
        `<w:p>${mark("begin")}${instr(" GREETINGLINE \\l 1033 ")}${mark("separate")}${r("<w:t>«GreetingLine»</w:t>")}${mark("end")}</w:p>` +
        // One that said nothing to the last recipient.
        `<w:p>${mark("begin")}${instr(" IF ")}${mark("begin")}${instr(" MERGEFIELD Town ")}${mark("end")}${instr(' = "Oslo" "" "by post" ')}${mark("separate")}${mark("end")}</w:p>`,
    );
    expect(texts(doc.blocks)).toEqual(["A «Town»", "«Post code»", "home", "«GreetingLine»", "by post"]);
    expect(mergeFieldsOf(doc)).toEqual({ names: ["Town", "Post code", "Company"], composed: true });
    expect(texts(fillDocument(doc, ["town", "post_code"], ["Bergen", "5003"]).blocks)).toEqual(["A Bergen", "5003", "away", "«GreetingLine»", "by post"]);
    expect(part(writeDocx(doc).bytes, "document.xml")).toContain(" GREETINGLINE \\l 1033 ");
  });
});

describe("merge fields beside captions and cross-references", () => {
  const offer = (...more: string[]): Document => {
    const b = DocumentBuilder.create();
    b.paragraph("Dear ").mergeField("Name").text(", see ").crossReference("sales").text(".");
    for (const text of more) b.caption("Figure", text);
    return b.caption("Figure", "Sales", { bookmark: "sales" }).paragraph("For ").mergeField("Name").build();
  };
  const reads = (doc: Document): string[] => texts(resolveReferences(doc).doc.blocks);
  const own = (name: string): string[] => [`Dear ${name}, see Figure 2.`, "Figure 1: Costs", "Figure 2: Sales", `For ${name}`];

  it("are both fields in the file and after it", () => {
    const doc = offer("Costs");
    expect(reads(doc)).toEqual(own("«Name»"));
    const back = runImport(writeDocx(doc).bytes).doc;
    expect(reads(back)).toEqual(own("«Name»"));
    expect(Object.values(back.fields!).map((f) => f.spec?.type).sort()).toEqual(["MERGEFIELD", "MERGEFIELD", "REF", "SEQ", "SEQ"]);
  });

  it("number each letter from the start, also in Word", () => {
    const all = combineLetters(["Ada", "Ben"].map((name, n) => fillDocument(offer("Costs"), ["Name"], [name], n)))!;
    const { bytes } = writeDocx(all);
    expect(reads(runImport(bytes).doc)).toEqual([...own("Ada"), ...own("Ben")]);
    expect(part(bytes, "document.xml").match(/ SEQ Figure [^<]*\\r 1 /g)).toHaveLength(1);
  });

  it("aren't differences when only a number moved", () => {
    const [before, after] = [offer(), offer("Costs")].map((d) => runImport(writeDocx(d).bytes).doc) as [Document, Document];
    const { doc, changes } = compareDocuments(before, after);
    expect(changes.map((c) => [c.kind, c.before, c.after])).toEqual([["insert", "", "Figure 1: Costs"]]);
    expect(reads(runImport(writeDocx(doc).bytes).doc)).toEqual(own("«Name»"));
  });
});

it("writes a line break within a paragraph as one", () => {
  const p: Paragraph = { ...(letter().blocks[0] as Paragraph), runs: [{ text: "Harbour 3\vOslo\tNorway", style: DEFAULT_CHAR_STYLE }] };
  const xml = part(writeDocx({ ...letter(), blocks: [p], footnotes: {} }).bytes, "document.xml");
  expect(xml).toContain("<w:t>Harbour 3</w:t><w:br/><w:t>Oslo</w:t><w:tab/><w:t>Norway</w:t>");
});

it("counts the pages of each letter for itself", async () => {
  await installMeasureHost();
  const long = letter();
  long.blocks.push({ ...(long.blocks[1] as Paragraph), id: "more", runs: [{ text: "x", style: DEFAULT_CHAR_STYLE }], style: { ...(long.blocks[1] as Paragraph).style, pageBreakBefore: true } });
  const all = combineLetters([long, letter()].map((d) => fillDocument(d, ["First Name", "Company", "Title"], ["Ada", "x", ""])))!;
  const footers = (doc: Document): string[] =>
    createLayoutEngine().layout(doc).pages.map((p) => p.footer!.flatMap((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.text))).join("").replace(/ /g, ""));
  expect(footers(all)).toEqual(["Page1of2", "Page2of2", "Page1of1"]);
  const { bytes } = writeDocx(all);
  const footerParts = Object.entries(unzipSync(bytes)).filter(([name]) => name.startsWith("word/footer"));
  expect(footerParts.map(([, xml]) => strFromU8(xml).includes(" SECTIONPAGES "))).toEqual([true, true]);
  expect(part(bytes, "document.xml").match(/<w:pgNumType w:start="1"/g)).toHaveLength(2);
  expect(footers({ ...runImport(bytes).doc })).toEqual(["Page1of2", "Page2of2", "Page1of1"]);
});
