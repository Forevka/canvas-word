// Tracked changes and comparisons in what Zotero, Mendeley and EndNote wrote. When Word has
// accepted or refused them, each field must still have both of its ends, or the program
// doesn't find it again; and hold what it should, which the program replaces.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyOps, applyReviewOp, compareDocuments, emptyReview, paragraphsOf, textOfRuns, type DocPosition, type Document } from "@cw/shared";
import { deleteBackward, insertText } from "../../editor/commands";
import type { Command } from "../../editor/state";
import { CONTENT_TYPES_XML, documentXml, makeDocx, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { intercept } from "../intercept";
import { runExport } from "./exportReview";
import { runImport as runReviewed } from "./importReview";
import { ins, settle } from "./word";

const run = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const opens = (code: string): string => `${mark("begin")}<w:r><w:instrText xml:space="preserve">${code}</w:instrText></w:r>${mark("separate")}`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const list = (...entries: string[]): string => entries.map((x, i) => p((i === 0 ? opens(" ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY ") : "") + run(x) + (i === entries.length - 1 ? mark("end") : ""))).join("");
const CITING = p(run("As ") + opens(" ADDIN ZOTERO_ITEM CSL_CITATION {} ") + run("(Ray, 2020)") + mark("end") + run(" says."));
const text = (s: string): string => p(run(s));
const open = (body: string): Document => runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) })).doc;

/** The text, with each field in braces, and the end of each paragraph as "/". */
function reads(bytes: Uint8Array): string {
  const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
  const says: boolean[] = [];
  let out = "";
  for (const [all, type, code, t] of xml.matchAll(/<w:fldChar w:fldCharType="(\w+)"|<w:instrText[^>]*>([^<]*)<|<w:t(?: [^>]*)?>([^<]*)<|<\/w:p>/g)) {
    if (type === "begin") says.push(false);
    else if (type === "separate") {
      says[says.length - 1] = true;
      out += "{";
    } else if (type === "end") out += says.pop() ? "}" : "?";
    else if (code !== undefined) expect(says.at(-1)).toBe(false);
    else out += t ?? (all === "</w:p>" ? "/" : "");
  }
  expect(says).toEqual([]);
  return out;
}
const saved = async (doc: Document): Promise<string> => reads((await runExport(doc, "docx")).bytes);
const [ONE, TWO, THREE, FOUR] = ["Adams wrote the first long entry.", "Baker wrote the second long entry.", "Clark wrote the third long entry.", "Davis wrote the fourth long entry."] as const;

describe("a comparison of lists of sources", () => {
  const within = (l: string): string => CITING + text("Sources") + l + text("After.");
  const all = within(list(ONE, TWO, THREE));
  const cases: Record<string, [before: string, after: string]> = {
    "an entry changed": [all, within(list(ONE, TWO.replace("second", "other"), THREE))],
    "the first entry changed": [all, within(list(FOUR, TWO, THREE))],
    "one came in the middle": [within(list(ONE, THREE)), all],
    "one came first": [within(list(TWO, THREE)), all],
    "two came last": [within(list(ONE)), all],
    "the first went": [all, within(list(TWO, THREE))],
    "the last two went": [all, within(list(ONE))],
    "all others": [all, within(list("New one.", "New two."))],
    "the list came": [CITING + text("Sources") + text("After."), all],
    "the list went": [all, CITING + text("Sources") + text("After.")],
    "the last became the first": [all, within(list(THREE, ONE, TWO))],
    "the first became the last": [all, within(list(TWO, THREE, ONE))],
    "the list moved": [all, CITING + text("Sources") + text("After.") + list(ONE, TWO, THREE) + text("End.")],
    "the list moved and changed": [text("A.") + list("One.", "Two.") + text("This stays here.") + text("B."), text("A.") + text("This stays here.") + list("Three.", "Four.", "Five.") + text("B.")],
    "it has other options now": [all, within(list(ONE, FOUR)).replace("BIBL {}", 'BIBL {"omitted":[]}')],
    "two lists": [text("I") + list(ONE, TWO) + text("II") + list(THREE), text("I") + list(ONE) + text("II") + list(THREE, FOUR)],
    "at the end of the document": [text("I") + list(ONE, TWO), text("I") + list(ONE, TWO, THREE)],
    "a citation changed": [all, all.replace("(Ray, 2020)", "(Ray, 2020; Sun, 2021)")],
  };
  for (const [what, [a, b]] of Object.entries(cases)) {
    it(`leaves each whole: ${what}`, async () => {
      const [before, after] = [open(a), open(b)];
      const { doc, changes, marks } = compareDocuments(before, after);
      const { bytes } = await runExport(doc, "docx", {}, undefined, undefined, undefined, { changes, marks, author: { id: "x", firstName: "Second", lastName: "" }, at: 0 });
      expect(reads(settle(bytes, "accept"))).toBe(await saved(after));
      expect(reads(settle(bytes, "reject"))).toBe(await saved(before));
    });
  }
});

describe("suggestions in a list of sources", () => {
  const doc = open(CITING + text("Sources") + list("Entry one.", "Entry two.", "Entry three.") + text("After."));
  const at = (starts: string, offset: number): DocPosition => ({ blockId: paragraphsOf(doc).find((q) => textOfRuns(q.runs).startsWith(starts))!.id, offset });
  const cases: Record<string, [command: Command, from: DocPosition, to: DocPosition, accepted?: string]> = {
    // The line that is left is in the field: the program takes it away with the rest.
    "the text of the first entry": [deleteBackward(), at("Entry one", 0), at("Entry one", 10), "As {(Ray, 2020)} says./Sources/{/Entry two./Entry three.}/After./"],
    "the first entry": [deleteBackward(), at("Entry one", 0), at("Entry two", 0)],
    "the first word": [deleteBackward(), at("Entry one", 0), at("Entry one", 6)],
    "the last entry": [deleteBackward(), at("Entry two", 10), at("Entry three", 12)],
    "from the text before it into it": [deleteBackward(), at("Sources", 3), at("Entry two", 6)],
    "from it into the text after it": [deleteBackward(), at("Entry two", 6), at("After", 2)],
    "all of it": [deleteBackward(), at("Sources", 7), at("Entry three", 12)],
    "all of its text": [deleteBackward(), at("Entry one", 0), at("Entry three", 12)],
    "a citation": [deleteBackward(), at("As ", 3), at("As ", 14)],
    "text within it": [insertText("new "), at("Entry two", 6), at("Entry two", 6)],
    "text right before it": [insertText("new "), at("Entry one", 0), at("Entry one", 0)],
    "text right after it": [insertText(" new"), at("Entry three", 12), at("Entry three", 12)],
  };
  for (const [what, [command, anchor, focus, accepted]] of Object.entries(cases)) {
    it(`leave it whole: ${what}`, async () => {
      const edit = command({ doc, selection: { anchor, focus } })!;
      const { core, reviewOps } = intercept(edit, emptyReview("d"), doc, { id: "ann", firstName: "Ann", lastName: "" }, 1)!;
      const review = reviewOps.reduce((r, op) => applyReviewOp(r, op).layer, emptyReview("d"));
      const { bytes } = await runExport(applyOps(doc, core.ops), "docx", {}, undefined, undefined, review);
      expect(reads(settle(bytes, "accept"))).toBe(accepted ?? (await saved(applyOps(doc, edit.ops))));
      expect(reads(settle(bytes, "reject"))).toBe(await saved(doc));
    });
  }
});

it("what EndNote and Mendeley Cite keep in a file is in it after saving, so there is nothing to say of it", async () => {
  const REL = "http://schemas.microsoft.com/office/2011/relationships";
  const DATA = "PEVuZE5vdGU+PENpdGU+PEF1dGhvcj5SYXk8L0F1dGhvcj48L0NpdGU+PC9FbmROb3RlPg==";
  const begin = `<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">${DATA}</w:fldData></w:fldChar></w:r>`;
  const code = (text: string): string => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
  const endnote = begin + code(" ADDIN EN.CITE ") + begin + code(" ADDIN EN.CITE.DATA ") + mark("end") + mark("separate") + run("(Ray, 2019)") + mark("end");
  const tag = `MENDELEY_CITATION_v3_${"eyJjaXRhdGlvbklEIjoiMSJ9".repeat(40)}`; // the citation itself
  const mendeley = `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>${run("(Sun, 2021)")}</w:sdtContent></w:sdt>`;
  const extension = '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{1}"><we:properties><we:property name="MENDELEY_CITATIONS" value="[{&quot;id&quot;:1}]"/></we:properties></we:webextension>';
  const panes = '<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"><wetp:taskpane dockstate="right" visibility="0" width="350" row="0"><wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>';
  const type = (part: string, kind: string): string => `<Override PartName="/word/webextensions/${part}.xml" ContentType="application/vnd.ms-office.${kind}+xml"/>`;
  let bytes: Uint8Array = makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML.replace("</Types>", `${type("taskpanes", "webextensiontaskpanes")}${type("webextension1", "webextension")}</Types>`),
    "_rels/.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", target: "word/document.xml" }, { id: "rId2", type: `${REL}/webextensiontaskpanes`, target: "word/webextensions/taskpanes.xml" }]),
    "word/document.xml": documentXml(p(run("As ") + endnote + run(" and ") + mendeley + ins(" say"))),
    "word/webextensions/taskpanes.xml": panes,
    "word/webextensions/_rels/taskpanes.xml.rels": relsXml([{ id: "rId1", type: `${REL}/webextension`, target: "webextension1.xml" }]),
    "word/webextensions/webextension1.xml": extension,
  });
  for (let i = 0; i < 3; i++) {
    const { doc, review, warnings } = runReviewed(bytes, undefined, { tracked: true });
    expect(warnings).toEqual([]);
    bytes = (await runExport(doc, "docx", {}, undefined, undefined, review)).bytes;
    const parts = unzipSync(bytes);
    const xml = strFromU8(parts["word/document.xml"]!);
    expect([xml.split(DATA).length - 1, xml.split(tag).length - 1]).toEqual([2, 1]);
    expect(strFromU8(parts["word/webextensions/webextension1.xml"]!)).toBe(extension);
    expect(strFromU8(parts["_rels/.rels"]!)).toContain(`${REL}/webextensiontaskpanes`);
  }
});
