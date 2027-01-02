import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, emptyReview, type Document, type ShapeBlock } from "@cw/shared";
import { describeShapeMoved, describeShapeSelected } from "../a11y/shapeAnnounce";
import { insertContentControl } from "../editor/commands";
import { copyObjects } from "../input/clipboard";
import { ENGLISH, useTexts } from "./texts";
import { ukrainian as uk } from "./uk";

const document = (text: string, lang?: string): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } },
  blocks: [{ kind: "paragraph", id: "p", revision: 0, style: DEFAULT_PARA_STYLE, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...(lang && { lang: { val: lang } }) } }] }],
});
const rect: ShapeBlock = { kind: "shape", id: "s", revision: 0, geometry: { preset: "rect" }, widthPx: 10, heightPx: 10, align: "left" };
const placeholderIn = (doc: Document): string => {
  const at = { blockId: "p", offset: 0 };
  const tr = insertContentControl("richText")({ doc, selection: { anchor: at, focus: at } });
  return tr!.ops.flatMap((op) => (op.type === "insertText" ? [op.text] : [])).join("");
};

afterEach(() => useTexts(ENGLISH, {}));

describe("what goes into a document", () => {
  it("is in the language of the text, however Word marked it", () => {
    for (const lang of [undefined, "uk", "uk-UA", "en-US"]) expect(placeholderIn(document("Це речення написане українською.", lang))).toMatch(/^Клацніть/);
  });

  it("isn't in the language of the interface", () => {
    useTexts("uk", uk);
    expect(placeholderIn(document("This sentence is in English."))).toMatch(/^Click/);
    const doc = document("This sentence is in English.");
    expect(copyObjects({ ...doc, blocks: [...doc.blocks, rect] }, emptyReview("d"), new Set(["s"])).text.trim()).toBe("Rectangle");
    expect(describeShapeSelected(rect)).toBe("Прямокутник, виділено");
  });
});

it("doesn't say minus zero", () => {
  expect(describeShapeMoved(rect, -0.3, 5)).toBe("Rectangle moved to 0, 5 pixels");
});
