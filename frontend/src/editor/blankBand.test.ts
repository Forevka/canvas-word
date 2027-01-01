// Headers and footers that a document doesn't have yet: begun with what is typed or inserted,
// gone again with undo or when a suggestion is rejected, and nothing of them in an unused one.
import "../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import {
  applyOp, applyOps, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, rejectSuggestion, textOfRuns, transformBoth,
  type Block, type Document, type Op, type Paragraph,
} from "@cw/shared";
import { writeDocx } from "../export/docx/writeDocx";
import { runExport } from "../export/pipeline";
import { runImport } from "../import/docx/pipeline";
import { createLayoutEngine } from "../layout/engine";
import { hitTestSelectableObject, objectRect, storyTree } from "../layout/geometry";
import { intercept } from "../review/intercept";
import { ME, Suggesting } from "../review/test-suggesting";
import { blankBand, useOfBlank, withBlank, withInsertion } from "./blankBand";
import { insertCaptionListCmd } from "./referenceCommands";
import {
  deleteImage, insertColumnBreak, insertEndnoteCmd, insertFootnoteCmd, insertImage, insertImageInCell, insertPageBreak, insertPageNumberLine,
  insertSectionBreak, insertTable, insertText, insertTocCmd, setParaProps,
} from "./commands";
import type { Command, EditorState } from "./state";
import { say } from "../texts/en/menus";

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const p = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
const withHeader = (...header: Block[]): Document => { const d = blankDocument(); return { ...d, section: { ...d.section, header } }; };
const read = (blocks: readonly Block[] = []): string =>
  blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind === "table" ? `<${b.rows.map((r) => r.cells.map((c) => read(c.blocks)).join("|")).join("||")}>` : `[${b.kind}]`)).join("/");
const state = (doc: Document, blockId: string, offset = 0): EditorState => {
  const at = { blockId, offset };
  return { doc, selection: { anchor: at, focus: at } } as EditorState;
};
/** The document after it, once it was seen that undo gives the one before. */
const run = (doc: Document, command: Command, blockId: string, offset = 0): Document => {
  const inverses: Op[] = [];
  const now = command(state(doc, blockId, offset))!.ops.reduce((d, op) => {
    const done = applyOp(d, op);
    inverses.unshift(done.inverse);
    return done.doc;
  }, doc);
  expect(read(applyOps(now, inverses).section.header)).toBe(read(doc.section.header));
  return now;
};
/** What the editor stores and sends when that is done in the empty header. */
const begins = (doc: Document, command: Command): { ops: Op[]; blank: Paragraph } => {
  const blank = blankBand(doc, "header");
  const ops = command(state(withBlank(doc, blank)!, blank.block.id))!.ops;
  expect(useOfBlank(ops, blank)).toBe("content");
  return { ops: withInsertion(doc, ops, blank), blank: blank.block };
};

describe("a header that nobody typed into yet", () => {
  it("is shown where there is none, and only there", () => {
    const doc = blankDocument();
    expect(read(withBlank(doc, blankBand(doc, "header"))!.section.header)).toBe("");
    expect(withBlank(doc, blankBand(doc, "header"))!.section.header).toHaveLength(1);
    expect(withBlank(withHeader(p("h", "")), blankBand(doc, "header"))).toBeNull();
    expect(withBlank(withHeader(p("h", "")), blankBand(doc, "headerEven"))).not.toBeNull();
    expect(doc.section.header).toBeUndefined();
  });

  it("isn't stored for its looks or for an edit elsewhere", () => {
    const doc = blankDocument();
    const blank = blankBand(doc, "header");
    const shown = withBlank(doc, blank)!;
    expect(useOfBlank(setParaProps({ align: "center" })(state(shown, blank.block.id))!.ops, blank)).toBe("look");
    expect(useOfBlank(insertText("x")(state(shown, doc.blocks[0]!.id))!.ops, blank)).toBe("none");
  });

  it("gets its paragraph with the first thing in it, and undo takes both away", () => {
    for (const [command, header] of [[insertText("Hi"), "Hi"], [insertTable(1, 2), "<|>/"], [insertImage(PNG, 20, 20), "[image]/"]] as const) {
      const doc = blankDocument();
      const { ops } = begins(doc, command);
      const inverses: Op[] = [];
      const now = ops.reduce((d, op) => {
        const done = applyOp(d, op);
        inverses.unshift(done.inverse);
        return done.doc;
      }, doc);
      expect(read(now.section.header)).toBe(header);
      expect(applyOps(now, inverses).section.header ?? []).toEqual([]);
    }
  });

  it("keeps what two people typed who began it at the same time", () => {
    const doc = blankDocument();
    const [ann, ben] = [begins(doc, insertText("Ann")).ops, begins(doc, insertText("Ben")).ops];
    const [annLater, benLater] = transformBoth(ann, ben, "left");
    const [one, other] = [read(applyOps(applyOps(doc, ann), benLater).section.header), read(applyOps(applyOps(doc, ben), annLater).section.header)];
    expect(one).toBe(other);
    expect(one.split("/").sort()).toEqual(["Ann", "Ben"]);
  });

  it("is part of the suggestion when suggesting", () => {
    const s = new Suggesting(blankDocument());
    const { ops } = begins(s.doc, insertText("Draft"));
    const r = intercept({ ops, selectionAfter: null, origin: "typing" }, s.review, s.doc, ME, 1);
    s.apply(r.core.ops);
    for (const op of r.reviewOps) if (op.type === "addSuggestion") s.review = { ...s.review, suggestions: [...s.review.suggestions, op.s] };
    expect(read(s.doc.section.header)).toBe("Draft");
    while (s.review.suggestions[0]) s.settle(s.review.suggestions[0].id, rejectSuggestion);
    expect(s.doc.section.header ?? []).toEqual([]);
  });

  it("leaves nothing in the saved file once it was taken back", () => {
    const headers = (d: Document): string[] => Object.keys(unzipSync(writeDocx(d, {}).bytes)).filter((name) => /header\d/.test(name));
    expect(headers(withHeader())).toEqual([]);
    expect(headers(withHeader(p("h", "")))).toHaveLength(1);
    const first = withHeader(p("h", "On the others"));
    expect(headers({ ...first, section: { ...first.section, headerFirst: [] } })).toHaveLength(2);
  });
});

describe("what is inserted in a header", () => {
  it("goes there, without an empty line above it", () => {
    const doc = withHeader(p("h", "Ourhouse"), p("i", "Street"));
    expect(read(run(doc, insertTable(1, 2), "h").section.header)).toBe("<|>/Ourhouse/Street");
    expect(read(run(doc, insertImage(PNG, 20, 20), "h", 3).section.header)).toBe("Our/[image]/house/Street");
    expect(read(run(doc, insertImage(PNG, 20, 20), "h", 8).section.header)).toBe("Ourhouse/[image]//Street");
    expect(read(run(doc, insertImage(PNG, 20, 20), "i", 6).section.header)).toBe("Ourhouse/Street/[image]/");
    for (const b of run(doc, insertTable(1, 2), "h", 3).blocks) expect(b.kind).toBe("paragraph");
  });

  it("can be a picture in a cell, and a picture can be deleted", () => {
    const table = run(withHeader(p("h", "x")), insertTable(1, 2), "h");
    const cell = (table.section.header![0] as Extract<Block, { kind: "table" }>).rows[0]!.cells[1]!.blocks[0]!.id;
    expect(read(run(table, insertImageInCell(PNG, 9, 9), cell).section.header)).toBe("<|[image]/>/x");
    const pictured = run(withHeader(p("h", "x")), insertImage(PNG, 20, 20), "h");
    const gone = deleteImage(pictured.section.header![0]!.id)(state(pictured, "h"))!;
    expect(read(applyOps(pictured, gone.ops).section.header)).toBe("x");
    expect(gone.selectionAfter?.focus.blockId).toBe("h");
  });

  it("is a page number in a line of its own", () => {
    for (const [text, header] of [["", 1], ["Ours", 2]] as const) {
      const now = run(withHeader(p("h", text)), insertPageNumberLine(), "h");
      const line = now.section.header!.at(-1) as Paragraph;
      expect(now.section.header).toHaveLength(header);
      expect(line.style.align).toBe("center");
      expect(now.fields![line.runs.find((r) => r.style.fieldId)!.style.fieldId!]!.name).toBe("PAGE");
    }
  });

  it("isn't what only the text can have", () => {
    const names = [insertPageBreak(), insertColumnBreak(), insertSectionBreak(), insertFootnoteCmd(), insertEndnoteCmd(), insertTocCmd()].map((c) => say(`menus.${c.textOnly!}OnlyInText`));
    const isNot = (what: string) => `${what} isn't possible in a header or footer. Esc goes back to the text.`;
    expect(names).toEqual(["A page break", "A column break", "A section break", "A footnote", "An endnote", "A table of contents"].map(isNot));
    expect(insertTable(1, 1).textOnly).toBeUndefined();
    expect(insertCaptionListCmd("Figure")(state(withHeader(p("h", "x")), "h"))).toBeNull();
  });

  it("is found on its page, where the text has nothing", () => {
    const doc = run(withHeader(p("h", "x")), insertImage(PNG, 40, 30), "h");
    const id = doc.section.header![0]!.id;
    const tree = createLayoutEngine().layout(doc);
    expect(objectRect(tree, id)).toBeNull();
    const story = storyTree(tree, { band: "header", pageIndex: 0 });
    expect(storyTree(tree, { band: "header", pageIndex: 0 })).toBe(story);
    expect(storyTree(tree, null)).toBe(tree);
    const at = objectRect(story, id)!;
    expect([at.pageIndex, at.width, at.height]).toEqual([0, 40, 30]);
    expect(hitTestSelectableObject(story, 0, at.x + 5, at.y + 5, { band: "header", pageIndex: 0 })?.blockId).toBe(id);
  });

  it("is in the .docx and the PDF", async () => {
    let doc = run(withHeader(p("h", "x")), insertImage(PNG, 40, 30), "h");
    doc = run(doc, insertTable(1, 2), "h");
    const images = { [PNG]: Uint8Array.from(atob(PNG.split(",")[1]!), (c) => c.charCodeAt(0)) };
    expect(read(runImport(writeDocx(doc, images).bytes).doc.section.header)).toBe("[image]/<|>/x");
    const pdf = strFromU8((await runExport(doc, "pdf", images)).bytes, true);
    expect(pdf.match(/\/Subtype\s*\/Image/g)?.length ?? 0).toBeGreaterThan(0);
  });
});
