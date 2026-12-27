// A template's placeholder: typing replaces it with ordinary text, deleting that shows it again.
import { acceptSuggestion, applyOps, applyReviewOp, rejectSuggestion, textOfRuns, type Document, type FieldSpec, type Paragraph, type ReviewLayer, type UserInfo } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { DocumentBuilder } from "../builder";
import { intercept } from "../review/intercept";
import { deleteBackward, insertFieldCmd, insertFragment, insertText, keepingFormField, overPlaceholder, setSdtContent } from "./commands";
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

  it("shows again when what was suggested over it is rejected", () => {
    const doc = built();
    const id = Object.keys(doc.sdts!)[0]!;
    const state = { doc, selection: null, pendingStyle: null } as unknown as EditorState;
    const none: ReviewLayer = { docId: "d", baseVersion: 0, suggestions: [], threads: [] };
    const made = intercept(setSdtContent(id, "Ann")(state)!, none, doc, { id: "u" } as UserInfo, 1);
    let rejected = applyOps(doc, made.core.ops);
    let layer = made.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, none);
    // The words that went and the words that came are a suggestion each.
    for (const s of [...layer.suggestions].reverse()) {
      const res = rejectSuggestion(rejected, layer, s.id)!;
      rejected = applyOps(rejected, res.ops);
      layer = res.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, layer);
    }
    expect(textOfRuns(first(rejected).runs)).toBe("By [Your name].");
    expect(rejected.sdts![id]!.placeholder).toBe(true);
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

  it("in a caption is the words alone, without the number", () => {
    const caption = built().blocks[1] as Paragraph;
    expect(caption.runs.filter((r) => r.style.sdtPath).map((r) => r.text)).toEqual(["What is shown"]);
  });
});
