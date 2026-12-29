// A file whose tracked changes can't be read still opens.
import { textOfRuns, type Block } from "@cw/shared";
import { expect, it, vi } from "vitest";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { ImportError } from "../../import/docx/types";
import { runImport } from "./importReview";
import { box, by, CASES, del, ins, MARK_DEL, p, r, row, table, wordText } from "./word";

vi.mock("./stories", async (original) => ({ ...(await original<typeof import("./stories")>()), storiesOf: () => { throw new Error("paragraph i0 not found"); } }));

const file = (body: string): Uint8Array => makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) });
const texts = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((x) => x.cells.flatMap((c) => texts(c.blocks))) : []));

it.each([true, false])("opens with the changes accepted, and says so (tracked: %s)", (tracked) => {
  const said = vi.spyOn(console, "error").mockImplementation(() => {});
  const gone = `<w:del ${by()}/>`;
  const moved = p(`<w:moveFrom ${by()}>${r("there")}</w:moveFrom><w:moveTo ${by()}>${r("here")}</w:moveTo>`);
  const noted = p(`<w:commentRangeStart w:id="1"/>${r("noted")}<w:commentRangeEnd w:id="1"/>`);
  const o = runImport(file(p(r("a ") + del("old") + ins("new")) + moved + noted + table(row([r("stays")]), row([r("went")], gone)) + table(row([r("all went")], gone)) + p(r("z"))), undefined, { tracked });
  expect([texts(o.doc.blocks), o.warnings.map((w) => w.code)]).toEqual([["a new", "here", "noted", "stays", "z"], ["tracked-changes", "comments", ...(tracked ? ["changes-accepted"] : [])]]);
  if (tracked) expect(o.warnings.at(-1)).toEqual({ code: "changes-accepted", message: "The tracked changes in this file (6) couldn't be read, and were all accepted. Its comments were left out. The file itself is unchanged until it is saved over.", count: 6, places: [{ place: "whole-file", count: 6 }] });
  expect(said.mock.calls.map(([, e]) => String(e))).toEqual(["Error: paragraph i0 not found"]);
  said.mockRestore();
  expect(o.review).toEqual(tracked ? { docId: "local", baseVersion: 0, suggestions: [], threads: [] } : undefined);
});
it.each(Object.entries({
  ...CASES,
  "in a cell and at its end": `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${p(r("a "), MARK_DEL)}${p(del("x") + r("b"))}${p(del("last"), MARK_DEL)}</w:tc></w:tr></w:tbl>${p(r("z"))}`,
  "text left before a table": p(r("a") + del("b"), MARK_DEL) + table(row([r("c")])) + p(r("z")),
}))("%s: it opens with the text that Word has once all is accepted", (_name, body) => {
  const said = vi.spyOn(console, "error").mockImplementation(() => {});
  const { doc } = runImport(file(body), undefined, { tracked: true });
  said.mockRestore();
  const word = wordText(documentXml(body), "accept");
  if (_name === "in a cell and at its end") word.splice(1, 0, ""); // a cell ends with a paragraph
  expect(texts(doc.blocks)).toEqual(word);
});
it("keeps the end of a section whose paragraph was removed, and joins those in a text box", () => {
  const said = vi.spyOn(console, "error").mockImplementation(() => {});
  const wide = `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>`;
  const { doc } = runImport(file(p(r("a")) + p(del("b"), MARK_DEL, wide) + p(box(p(r("in "), MARK_DEL) + p(r("one")))) + p(r("z"))), undefined, { tracked: true });
  said.mockRestore();
  expect(doc.blocks.filter((b) => b.kind === "paragraph" && b.style.sectionBreak)).toHaveLength(1);
  expect(JSON.stringify(doc.blocks)).toMatch(/"text":"in (?:one"|".*"text":"one")/);
  expect(doc.blocks.flatMap((b) => (b.kind === "shape" ? [b.text!.blocks.length] : []))).toEqual([1]);
});
it("still says what is wrong with a file that can't be opened at all", () => {
  expect(() => runImport(file(`${p(ins("a"))}<w:p>`), undefined, { tracked: true })).toThrow(ImportError);
});
