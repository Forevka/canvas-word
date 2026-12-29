// A file whose tracked changes can't be read still opens.
import { textOfRuns, type Block } from "@cw/shared";
import { expect, it, vi } from "vitest";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { ImportError } from "../../import/docx/types";
import { runImport } from "./importReview";
import { by, del, ins, p, r, row, table } from "./word";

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
it("still says what is wrong with a file that can't be opened at all", () => {
  expect(() => runImport(file(`${p(ins("a"))}<w:p>`), undefined, { tracked: true })).toThrow(ImportError);
});
