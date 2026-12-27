// A template's placeholder: typing replaces it with ordinary text, deleting that shows it again.
import { acceptSuggestion, applyOps, applyReviewOp, rejectSuggestion, textOfRuns, type Document, type FieldSpec, type Paragraph, type ReviewLayer, type UserInfo } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { DocumentBuilder } from "../builder";
import { simpleDocx } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { intercept } from "../review/intercept";
import { deleteBackward, deleteToType, insertFieldCmd, insertFragment, insertImage, insertText, keepingFormField, overPlaceholder, sdtAtPosition, setSdtContent, splitParagraph } from "./commands";
import type { Command, EditorState } from "./state";

const built = (): Document => {
  const b = DocumentBuilder.create({ idSeed: "ph" });
  b.paragraph("By ").contentControl({ type: "richText", placeholder: true }, "[Your name]", { color: "#767676" }).text(".");
  b.caption("Table", "What is shown", { placeholder: true });
  return b.build();
};
const run = (doc: Document, command: Command, from: number, to = from, block = 0): Document => {
  const id = doc.blocks[block]!.id;
  const made = command({ doc, selection: { anchor: { blockId: id, offset: from }, focus: { blockId: id, offset: to } }, pendingStyle: null } as unknown as EditorState)!;
  return applyOps(doc, made.ops);
};
const first = (doc: Document): Paragraph => doc.blocks[0] as Paragraph;

describe("a placeholder", () => {
  it("is replaced by ordinary text, and shows again when that is deleted", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const filled = run(doc, setSdtContent(id, "Ann"), 3);
    expect(textOfRuns(first(filled).runs)).toBe("By Ann.");
    expect(first(filled).runs.find((r) => r.text === "Ann")!.style.color).not.toBe("#767676");
    expect(filled.sdts![id]).toMatchObject({ placeholder: false, prompt: "[Your name]" });
    const emptied = run(filled, keepingFormField(deleteBackward()), 3, 6);
    expect(textOfRuns(first(emptied).runs)).toBe("By [Your name].");
    expect(emptied.sdts![id]!.placeholder).toBe(true);
    const gone = run(emptied, keepingFormField(deleteBackward()), 3, 14);
    expect(textOfRuns(first(gone).runs)).toBe("By .");
  });

  it("of a control without content is nothing to show again", () => {
    const { doc } = runImport(simpleDocx('<w:p><w:r><w:t xml:space="preserve">By </w:t></w:r><w:sdt><w:sdtPr><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent/></w:sdt><w:r><w:t>.</w:t></w:r></w:p>'));
    const id = Object.keys(doc.sdts!)[0]!;
    for (const command of [setSdtContent(id, "Ann"), overPlaceholder(insertText("Ann"))]) {
      const filled = run(doc, command, 3, 4);
      expect(first(filled).runs.map((r) => [r.text, !!r.style.hidden])).toEqual([["By ", false], ["Ann", false], [".", false]]);
      expect(filled.sdts![id]!.placeholder).toBe(false);
      expect(filled.sdts![id]!.prompt).toBeUndefined();
      expect(textOfRuns(first(run(filled, keepingFormField(deleteBackward()), 3, 6)).runs)).toBe("By .");
    }
  });

  describe("in a table", () => {
    const text = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
    const prompt = (t: string): string => `<w:sdt><w:sdtPr><w:temporary/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${text(t)}</w:sdtContent></w:sdt>`;
    const table = (...rows: string[][]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr/><w:p>${c}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
    const cells = (doc: Document): Paragraph[] => doc.blocks.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.map((c) => c.blocks[0] as Paragraph)) : []));

    it.each([
      ["each cell has its own", [[text("Date"), prompt("[Day]")], [text("Chair"), prompt("[Name]")]]],
      ["only one cell has text", [[prompt("[Day]"), ""], ["", ""]]],
    ])("isn't that of the other cells: %s", (_what, rows) => {
      const { doc } = runImport(simpleDocx(`${table(...rows)}<w:p/>`));
      for (const p of cells(doc)) {
        expect(sdtAtPosition(doc, { blockId: p.id, offset: 0 }), textOfRuns(p.runs)).toBe(p.runs[0]?.style.sdtPath?.[0] ?? null);
      }
      const [at] = cells(doc).filter((p) => p.runs[0]?.style.sdtPath).slice(-1);
      const made = overPlaceholder(insertText("B"))({ doc, selection: { anchor: { blockId: at!.id, offset: 0 }, focus: { blockId: at!.id, offset: textOfRuns(at!.runs).length } }, pendingStyle: null } as unknown as EditorState)!;
      expect(sdtAtPosition(applyOps(doc, made.ops), made.selectionAfter!.focus)).toBeNull();
    });

    it("that is around all of it is that of an empty cell, too", () => {
      const { doc } = runImport(simpleDocx(`${table([text("a"), text("b")], [text("c"), ""])}<w:p/>`));
      const ps = cells(doc);
      for (const p of ps.slice(0, 3)) p.runs = p.runs.map((r) => ({ ...r, style: { ...r.style, sdtPath: ["all"] } }));
      expect(sdtAtPosition(doc, { blockId: ps[3]!.id, offset: 0 })).toBe("all");
    });
  });

  it("is filled by a paste or a field as by typing", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const pasted = insertFragment({ inline: true, blocks: [{ runs: [{ text: "Ann", style: { ...first(doc).runs[0]!.style } }], style: first(doc).style }] });
    for (const command of [pasted, insertText("Ann"), insertFieldCmd({ type: "MERGEFIELD", name: "Ann" } as FieldSpec)]) {
      const made = run(doc, overPlaceholder(command), 3, 14);
      const filled = first(made).runs.filter((r) => r.style.sdtPath?.includes(id));
      expect(textOfRuns(filled)).toContain("Ann");
      expect(filled.every((r) => r.style.color !== "#767676")).toBe(true);
      expect(made.sdts![id]).toMatchObject({ placeholder: false, prompt: "[Your name]" });
    }
  });

  it("is not put back by a deletion that is only suggested", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const filled = run(doc, setSdtContent(id, "Ann"), 3);
    const at = { blockId: first(filled).id, offset: 3 };
    const state = { doc: filled, selection: { anchor: at, focus: { ...at, offset: 6 } }, pendingStyle: null } as unknown as EditorState;
    const none: ReviewLayer = { docId: "d", baseVersion: 0, suggestions: [], threads: [] };
    const made = intercept(keepingFormField(deleteBackward(), true)(state)!, none, filled, { id: "u" } as UserInfo, 1);
    const after = applyOps(filled, made.core.ops);
    expect(textOfRuns(first(after).runs)).toBe("By Ann.");
    expect(after.sdts![id]!.placeholder).toBe(false);
  });

  it("that is showing is not doubled by a suggested deletion", () => {
    const doc = built();
    const at = { blockId: first(doc).id, offset: 3 };
    const state = { doc, selection: { anchor: at, focus: { ...at, offset: 14 } }, pendingStyle: null } as unknown as EditorState;
    const none: ReviewLayer = { docId: "d", baseVersion: 0, suggestions: [], threads: [] };
    const made = intercept(keepingFormField(deleteBackward(), true)(state)!, none, doc, { id: "u" } as UserInfo, 1);
    expect(textOfRuns(first(applyOps(doc, made.core.ops)).runs)).toBe("By [Your name].");
    expect(made.reviewOps).toHaveLength(1);
  });

  const none: ReviewLayer = { docId: "d", baseVersion: 0, suggestions: [], threads: [] };
  /** `command` as a suggestion over what is from 3 to `to`, and what settling all of it leaves. */
  const settled = (doc: Document, command: Command, to: number, resolve: typeof rejectSuggestion, newestFirst: boolean): Document => {
    const at = { blockId: first(doc).id, offset: 3 };
    const state = { doc, selection: { anchor: at, focus: { ...at, offset: to } }, pendingStyle: null } as unknown as EditorState;
    const made = intercept(command(state)!, none, doc, { id: "u" } as UserInfo, 1);
    let out = applyOps(doc, made.core.ops);
    let layer = made.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, none);
    for (const s of newestFirst ? [...layer.suggestions].reverse() : [...layer.suggestions]) {
      const res = resolve(out, layer, s.id);
      if (!res) continue;
      out = applyOps(out, res.ops);
      layer = res.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, layer);
    }
    return out;
  };

  it("is not what a filled control shows when a suggested deletion of it is rejected", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const filled = run(doc, setSdtContent(id, "Ann"), 3);
    for (const newestFirst of [true, false]) {
      const back = settled(filled, keepingFormField(deleteBackward(), true), 6, rejectSuggestion, newestFirst);
      expect(textOfRuns(first(back).runs)).toBe("By Ann.");
      expect(back.sdts![id]!.placeholder).toBe(false);
    }
  });

  it("is not made of a control that was filled with its words, by what is settled elsewhere", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const filled = run(doc, setSdtContent(id, "[Your name]"), 3);
    const at = { blockId: first(filled).id, offset: 0 };
    const state = { doc: filled, selection: { anchor: at, focus: at }, pendingStyle: null } as unknown as EditorState;
    const made = intercept(insertText("So ")(state)!, none, filled, { id: "u" } as UserInfo, 1);
    const layer = made.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, none);
    const suggested = applyOps(filled, made.core.ops);
    const after = applyOps(suggested, acceptSuggestion(suggested, layer, layer.suggestions[0]!.id)!.ops);
    expect(after.sdts![id]!.placeholder).toBe(false);
  });

  describe("that goes away once something takes its place", () => {
    const template = (): Document => {
      const b = DocumentBuilder.create({ idSeed: "ph" });
      b.paragraph("").contentControl({ type: "richText", placeholder: true, temporary: true }, "[Your problem]", { color: "#767676" });
      b.paragraph("After");
      return b.build();
    };
    const texts = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
    const inControl = (doc: Document): boolean => doc.blocks.some((b) => b.kind === "paragraph" && b.runs.some((r) => r.style.sdtPath));

    it("leaves ordinary text, in which a paragraph can begin", () => {
      const typed = run(template(), overPlaceholder(insertText("Trams")), 0, 14);
      expect(texts(typed)).toEqual(["Trams", "After"]);
      expect(inControl(typed)).toBe(false);
      expect(first(typed).runs[0]!.style.color).not.toBe("#767676");
      expect(texts(run(typed, overPlaceholder(splitParagraph()), 5))).toEqual(["Trams", "", "After"]);
    });

    it("takes several paragraphs, a picture and a field", () => {
      const style = first(template()).style;
      const part = (text: string) => ({ runs: [{ text, style: first(template()).runs[0]!.style }], style });
      const pasted = run(template(), overPlaceholder(insertFragment({ inline: false, blocks: [part("One"), part("Two")] })), 0, 14);
      expect(texts(pasted)).toEqual(["One", "Two", "After"]);
      expect(texts(run(template(), overPlaceholder(insertImage("data:,", 10, 10)), 0, 14))).toEqual(["image", "After"]);
      expect(inControl(run(template(), overPlaceholder(insertFieldCmd({ type: "MERGEFIELD", name: "Ann" } as FieldSpec)), 0, 14))).toBe(false);
    });

    it("leaves nothing behind when it is deleted, also for an input method", () => {
      for (const command of [deleteBackward(), deleteToType(), splitParagraph()]) {
        const deleted = run(template(), overPlaceholder(command), 0, 14);
        expect(texts(deleted)[0]).toBe("");
        const typed = run(deleted, overPlaceholder(insertText("Trams")), 0);
        expect(first(typed).runs.map((r) => [r.text, r.style.sdtPath])).toEqual([["Trams", undefined]]);
        expect(first(typed).runs[0]!.style.color).not.toBe("#767676");
      }
    });

    it("comes back when the suggestion to replace it is rejected, and is gone when it is accepted", () => {
      const doc = template();
      const at = { blockId: first(doc).id, offset: 0 };
      const state = { doc, selection: { anchor: at, focus: { ...at, offset: 14 } }, pendingStyle: null } as unknown as EditorState;
      const end = (resolve: typeof rejectSuggestion): Document => {
        const made = intercept(overPlaceholder(insertText("Trams"))(state)!, none, doc, { id: "u" } as UserInfo, 1);
        let out = applyOps(doc, made.core.ops);
        let layer = made.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, none);
        for (const s of [...layer.suggestions]) {
          const res = resolve(out, layer, s.id);
          if (!res) continue;
          out = applyOps(out, res.ops);
          layer = res.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, layer);
        }
        return out;
      };
      expect(end(rejectSuggestion).blocks[0]).toMatchObject({ runs: first(doc).runs });
      expect(Object.values(end(rejectSuggestion).sdts!)[0]!.placeholder).toBe(true);
      expect(texts(end(acceptSuggestion))).toEqual(["Trams", "After"]);
      expect(inControl(end(acceptSuggestion))).toBe(false);
    });

    it("keeps that in a Word file", async () => {
      const { runExport } = await import("../review/ooxml/exportReview");
      const { bytes } = await runExport(template(), "docx");
      const back = runImport(bytes).doc;
      expect(Object.values(back.sdts!)[0]).toMatchObject({ placeholder: true, temporary: true });
    });
  });

  it("in a caption is the words alone, without the number", () => {
    const caption = built().blocks[1] as Paragraph;
    expect(caption.runs.filter((r) => r.style.sdtPath).map((r) => r.text)).toEqual(["What is shown"]);
  });
});
