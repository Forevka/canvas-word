// The fields of headers and footers: opened and saved, a file has them all as they were.
import "../../layout/test-canvas-setup";

import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyOps, textOfRuns, type Block, type Document, type Paragraph } from "@cw/shared";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

/** The fields of a part: how each is instructed, with those inside it in braces, and what it says.
 *  Not whose look it keeps: a name or a reference gets the switch for that when it is saved. */
const fieldsIn = (xml: string): [string, string][] => {
  const out: [string, string][] = [];
  const open: { instr: string; result: string; says: boolean }[] = [];
  for (const [, simple, type, instr, text] of xml.matchAll(/<w:fldSimple w:instr="([^"]*)"|w:fldCharType="(\w+)"|<w:instrText[^>]*>([^<]*)<|<w:t(?: [^>]*)?>([^<]*)</g)) {
    const f = open.at(-1);
    if (simple !== undefined) out.push([simple, ""]);
    else if (type === "begin") open.push({ instr: "", result: "", says: false });
    else if (type === "separate") f!.says = true;
    else if (type === "end") {
      open.pop();
      if (open.length > 0 && !open.at(-1)!.says) open.at(-1)!.instr += `{${f!.instr}}`;
      else out.push([f!.instr, f!.result]);
    } else if (instr !== undefined && !f!.says) f!.instr += instr;
    else if (text !== undefined && f?.says) f.result += text;
  }
  return out.map(([i, r]) => [i.replace(/&quot;/g, '"').replace(/\s*\\\* (?:MERGE|CHAR)FORMAT/g, "").replace(/\s+/g, " ").trim(), r]);
};
const bandsOf = (bytes: Uint8Array): Record<string, [string, string][]> => {
  const parts = unzipSync(bytes);
  return Object.fromEntries(Object.keys(parts).filter((n) => /word\/(header|footer)\d/.test(n)).sort().map((n) => [n.slice(5, -4), fieldsIn(strFromU8(parts[n]!))]));
};
const instructionsOf = (bytes: Uint8Array): string[] => Object.values(bandsOf(bytes)).map((fields) => fields.map(([i]) => i).join(" | ")).sort();
const saved = async (doc: Document): Promise<Uint8Array> => (await runExport(doc, "docx", {})).bytes;

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const instr = (text: string): string => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const field = (instruction: string, result: string): string => mark("begin") + instr(` ${instruction} `) + mark("separate") + result + mark("end");
const withHeader = (content: string, body = "<w:p/>"): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(`${body}<w:sectPr><w:headerReference w:type="default" r:id="h1"/></w:sectPr>`).replace("<w:document ", `<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `),
    "word/_rels/document.xml.rels": relsXml([{ id: "h1", type: REL_TYPES.header, target: "header1.xml" }]),
    "word/header1.xml": headerPartXml(content),
  });
const headerText = (doc: Document): string[] => (doc.section.header ?? []).map((b: Block) => (b.kind === "paragraph" ? textOfRuns(b.runs.filter((r) => !r.style.hidden)) : b.kind));

describe("the fields of a header", () => {
  const word = new Uint8Array(readFileSync(new URL("../../import/docx/__fixtures__/real-word-chapter-headers.docx", import.meta.url)));

  it("are all in the file that is saved, with those inside them", async () => {
    const before = instructionsOf(word);
    expect(before.join()).toContain('IF { PAGE } = 3 "three" "{ STYLEREF 2 }"');
    expect(before.join()).toContain("= { PAGE } - 1");
    const bytes = await saved(runImport(word).doc);
    expect(instructionsOf(bytes)).toEqual(before);
    expect(instructionsOf(await saved(runImport(bytes).doc)), "a second time").toEqual(before);
  });

  it("say in each part what the first page with it would", async () => {
    const parts = Object.values(bandsOf(await saved(runImport(word).doc)));
    const says = (instruction: string): string[] => parts.flatMap((fields) => fields.filter(([i]) => i === instruction).map(([, r]) => r));
    expect(says('STYLEREF "heading 1"')).toEqual(["Rivers"]);
    expect(says("STYLEREF 2 \\w")).toEqual(["Chapter 1.a)"]);
    expect(says('STYLEREF "Part Title"')).toEqual(["A Study of Rivers"]);
    expect(new Set(says("AUTHOR"))).toEqual(new Set(["Ann Example"]));
    expect(new Set(says("REF aim \\h"))).toEqual(new Set(["to follow the water"]));
  });

  it("are kept when the text beside them changes", async () => {
    const { doc } = runImport(withHeader(`<w:p>${run("File ")}${field("FILENAME \\p", run("C:\\old.docx"))}${run(" of ")}${field("TITLE", "")}</w:p>`));
    expect(headerText(doc)).toEqual(["File C:\\old.docx of "]);
    expect(bandsOf(await saved(doc)).header1).toEqual([["FILENAME \\p", "C:\\old.docx"], ["TITLE", ""]]);
    const typed = applyOps(doc, [{ type: "insertText", at: { blockId: doc.section.header![0]!.id, offset: 0 }, text: "The " }]);
    expect(bandsOf(await saved(typed)).header1).toEqual([["FILENAME \\p", "C:\\old.docx"], ["TITLE", ""]]);
  });

  it("can be ones that nobody knows, simple ones, and ones that never say anything", async () => {
    const header = `<w:p>${field('MYCHART "sales"', run("chart"))}<w:fldSimple w:instr=" AUTHOR ">${run("Ann")}</w:fldSimple>${mark("begin")}${instr(' TC "x" ')}${mark("end")}</w:p>`;
    const { doc } = runImport(withHeader(header));
    expect(headerText(doc)).toEqual(["chartAnn"]);
    expect(bandsOf(await saved(doc)).header1).toEqual([['MYCHART "sales"', "chart"], ["AUTHOR", "Ann"], ['TC "x"', ""]]);
  });

  it("show the page where one counts from it, and nothing of it in the file", async () => {
    const { doc } = runImport(withHeader(`<w:p>${mark("begin")}${instr(" = ")}${field("PAGE", instr("8"))}${instr(" - 1 ")}${mark("separate")}${run("7")}${mark("end")}</w:p>`));
    expect(headerText(doc)).toEqual(["{page}"]);
    expect(bandsOf(await saved(doc)).header1).toEqual([["= { PAGE } - 1", ""]]);
  });

  it("stay text if they take more than a paragraph, or have a picture's place in them", async () => {
    const two = `<w:p>${mark("begin")}${instr(" DOCPROPERTY Address ")}${mark("separate")}${run("One Street")}</w:p><w:p>${run("Some Town")}${mark("end")}</w:p>`;
    const broken = `<w:p>${field("DOCPROPERTY Address", `${run("One Street")}<w:r><w:br w:type="page"/></w:r>${run("Some Town")}`)}${field("AUTHOR", run("Ann"))}</w:p>`;
    for (const [header, fields] of [[two, []], [broken, [["AUTHOR", "Ann"]]]] as const) {
      const { doc } = runImport(withHeader(header));
      expect(headerText(doc).join(" ")).toContain("One Street");
      expect(bandsOf(await saved(doc)).header1).toEqual(fields);
      expect(Object.keys(doc.fields ?? {})).toHaveLength(fields.length);
    }
  });

  it("can take several lines", async () => {
    const { doc } = runImport(withHeader(`<w:p>${field("DOCPROPERTY Address", `${run("One Street")}<w:r><w:br/></w:r>${run("Some Town")}`)}</w:p>`));
    expect(headerText(doc)).toEqual(["One Street\vSome Town"]);
    expect(bandsOf(await saved(doc)).header1).toEqual([["DOCPROPERTY Address", "One StreetSome Town"]]);
  });

  it("have ids of their own, whatever was let go before them", () => {
    const body = `<w:p>${field("DATE", run("1/1/2026"))}</w:p>`;
    const { doc } = runImport(withHeader(`<w:p>${field("QUOTE a", `${run("a")}<w:r><w:br w:type="page"/></w:r>`)}${field("AUTHOR", run("Ann"))}${field("TITLE", run("T"))}</w:p>`, body));
    expect(Object.values(doc.fields!).map((f) => f.name)).toEqual(["DATE", "AUTHOR", "TITLE"]);
    const used = [...doc.blocks, ...doc.section.header!].flatMap((b) => (b as Paragraph).runs.map((r) => r.style.fieldId).filter(Boolean));
    expect(used.map((id) => doc.fields![id!]!.name)).toEqual(["DATE", "AUTHOR", "TITLE"]);
  });
});
