// A template's placeholder: typing replaces it with ordinary text, deleting that shows it again.
import { applyOps, textOfRuns, type Document, type Paragraph } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { DocumentBuilder } from "../builder";
import { deleteBackward, keepingFormField, setSdtContent } from "./commands";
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
    const again = run(emptied, keepingFormField(deleteBackward()), 3, 14);
    expect(textOfRuns(first(again).runs)).toBe("By [Your name].");
  });

  it("in a caption is the words alone, without the number", () => {
    const caption = built().blocks[1] as Paragraph;
    expect(caption.runs.filter((r) => r.style.sdtPath).map((r) => r.text)).toEqual(["What is shown"]);
  });
});
