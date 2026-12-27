// When the contents and the lists of captions are out of date, and what updating them does.
import "../layout/test-canvas-setup";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import {
  applyOps, bakeReview, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, isContentsEntry, mergeDocuments, resolveReferences, textOfRuns,
  type Block, type CharStyle, type Document, type Op, type Paragraph,
} from "@cw/shared";
import { runExport } from "../review/ooxml/exportReview";
import { runImport } from "../review/ooxml/importReview";
import { Suggesting } from "../review/test-suggesting";
import { insertText, insertTocCmd } from "./commands";
import { listsFileAnew, outdatedIn, updateContentsCmd, updateOutdatedCmd } from "./outdated";
import { insertCaptionCmd, insertCaptionListCmd } from "./referenceCommands";
import type { Command, EditorState } from "./state";

const p = (id: string, text: string, namedStyle?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...(namedStyle ? { namedStyle } : {}) },
});
const text = (b: Block): string => (b.kind === "paragraph" ? textOfRuns(b.runs) : "");
const at = (blockId: string, offset = 0): EditorState["selection"] => ({ anchor: { blockId, offset }, focus: { blockId, offset } });
const run = (doc: Document, command: Command, selection: EditorState["selection"] = null): Document =>
  resolveReferences(applyOps(doc, command({ doc, selection } as EditorState)?.ops ?? [])).doc;
const find = (doc: Document, says: string): Paragraph => doc.blocks.find((b): b is Paragraph => b.kind === "paragraph" && !b.style.tocEntry && text(b).includes(says))!;
const say = (doc: Document, old: string, text: string): Document => {
  const { id, runs } = find(doc, old);
  const start = textOfRuns(runs).indexOf(old);
  return resolveReferences(applyOps(doc, [{ type: "setRuns", blockId: id, runs: [{ text, style: runs.at(-1)!.style }], range: { start, end: start + old.length } }])).doc;
};
const contents = (doc: Document): string[] => doc.blocks.filter(isContentsEntry).map((e) => `${e.style.tocEntry!.level} ${text(e)}`);
const figures = (doc: Document): string[] => doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry?.tocId ? [text(b)] : []));
const update = (doc: Document): Document => run(doc, updateOutdatedCmd(outdatedIn(doc)!));
const everything = (doc: Document): Document => run(doc, updateContentsCmd());
const anew = (doc: Document): boolean => listsFileAnew({ doc, selection: null });

const made = (): Document => {
  let doc = {
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } }, stylesheet: defaultStylesheet(),
    blocks: [p("start", "Start"), p("one", "Methods", "Heading1"), p("text", "Body text"), p("two", "Results", "Heading2"), p("fig", "Below"), p("three", "Summary", "Heading1"), p("end", "Last")],
  } as unknown as Document;
  doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Noise" } as never), at("fig"));
  doc = run(doc, insertCaptionListCmd("Figure" as never), at("start"));
  return run(doc, insertTocCmd({ title: null }), at("start"));
};
const reload = (doc: Document): Document => JSON.parse(JSON.stringify(doc)) as Document;
const fromFile = async (doc = made()): Promise<Document> => reload(runImport((await runExport(doc, "docx", {})).bytes).doc);

describe.each([["made here", async () => made()], ["from a file", () => fromFile()]] as const)("lists %s", (_, open) => {
  it("are up to date, also when other text changes and after a reload", async () => {
    const doc = await open();
    expect(contents(doc)).toEqual(["1 Methods", "2 Results", "1 Summary"]);
    expect(figures(doc)).toEqual(["Figure 1: Noise"]);
    expect(outdatedIn(doc)).toBeNull();
    expect(outdatedIn(reload(say(doc, "Body", "Other")))).toBeNull();
  });

  it("follow a heading that was renamed, line by line", async () => {
    const before = await open();
    const doc = reload(say(before, "Results", "Noise at night"));
    expect(outdatedIn(doc)).toMatchObject({ contents: true, lists: [] });
    const now = update(doc);
    expect(contents(now)).toEqual(["1 Methods", "2 Noise at night", "1 Summary"]);
    const [was, is] = [before, now].map((d) => d.blocks.filter(isContentsEntry));
    expect([is![0], is![2]]).toEqual([was![0], was![2]]);
    const look = ({ runs, style }: Paragraph): unknown => [{ ...runs[0]!.style, link: undefined, carried: undefined }, style.tabStops, style.indentLeftPx];
    expect(look(is![1]!)).toEqual(look(was![1]!));
    expect(outdatedIn(now)).toBeNull();
  });

  it("get a new heading and lose one that is gone", async () => {
    let doc = await open();
    doc = applyOps(doc, [{ type: "insertBlock", index: doc.blocks.length - 1, block: p("new", "Outlook", "Heading1") }, { type: "removeBlock", blockId: find(doc, "Methods").id }]);
    expect(outdatedIn(doc)).toMatchObject({ contents: true });
    expect(contents(update(doc))).toEqual(["2 Results", "1 Summary", "1 Outlook"]);
    expect(outdatedIn(update(doc))).toBeNull();
  });

  it("get a caption that is new, and lose one that is gone", async () => {
    let doc = await open();
    const { id } = find(doc, "Noise");
    const said = applyOps(doc, [{ type: "insertText", at: { blockId: id, offset: 15 }, text: " at night" }]);
    expect(outdatedIn(said)).toBeNull(); // its line goes along by itself
    doc = run(resolveReferences(said).doc, insertCaptionCmd({ label: "Figure", text: "Trams" } as never), at(find(doc, "Last").id));
    expect(figures(doc)).toEqual(["Figure 1: Noise at night"]);
    expect(outdatedIn(doc)).toMatchObject({ contents: false, lists: [expect.any(String)] });
    expect(figures(update(doc))).toEqual(["Figure 1: Noise at night", "Figure 2: Trams"]);
    expect(outdatedIn(update(doc))).toBeNull();
    const without = applyOps(update(doc), [{ type: "removeBlock", blockId: id }]);
    expect(outdatedIn(without)).toMatchObject({ contents: false, lists: [expect.any(String)] });
    expect(figures(update(without))).toEqual(["Figure 1: Trams"]);
  });

  it("have all that changed with \"Everything\", which has nothing to do when nothing did", async () => {
    let doc = await open();
    expect(updateContentsCmd()({ doc, selection: null } as EditorState)).toBeNull();
    doc = run(say(doc, "Results", "Findings"), insertCaptionCmd({ label: "Figure", text: "Trams" } as never), at(find(doc, "Last").id));
    expect(anew(doc)).toBe(false);
    const now = everything(doc);
    expect([contents(now), figures(now)]).toEqual([["1 Methods", "2 Findings", "1 Summary"], ["Figure 1: Noise", "Figure 2: Trams"]]);
    expect(everything(now)).toEqual(now);
  });

  it("are the same state until something else changes", async () => {
    const doc = say(await open(), "Results", "Noise at night");
    const { state } = outdatedIn(doc)!;
    expect(outdatedIn(reload(say(doc, "Body", "Other")))!.state).toBe(state);
    expect(outdatedIn(say(doc, "Summary", "End"))!.state).not.toBe(state);
  });

  it("are looked at without what is only suggested, and updated with it", async () => {
    const e = new Suggesting(await open());
    const { id } = find(e.doc, "Results");
    e.selection = { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 7 } };
    e.run(insertText("Findings"));
    const baked = (): Document => bakeReview(e.doc, e.review, "reject");
    expect(outdatedIn(baked())).toBeNull();
    e.apply([{ type: "setRuns", blockId: find(e.doc, "Summary").id, runs: [{ text: "End", style: DEFAULT_CHAR_STYLE }] } as Op]);
    const outdated = outdatedIn(baked())!;
    e.apply(updateOutdatedCmd(outdated)({ doc: e.doc, selection: null, suggested: e.review } as EditorState)!.ops);
    expect(contents(e.doc)).toEqual(["1 Methods", "2 Findings", "1 End"]);
    expect(contents(baked())).toEqual(["1 Methods", "2 Results", "1 End"]);
    expect(outdatedIn(baked())).toBeNull();
  });
});

describe("contents from a file", () => {
  const note: Partial<CharStyle> = { footnoteRef: "n", verticalAlign: "super" };
  /** "Methods" was corrected by hand, "Summary" was taken out, and "Results" has a note. */
  const different = async (): Promise<Document> => {
    const doc = made();
    const [one, , three] = doc.blocks.filter(isContentsEntry);
    const { id } = find(doc, "Results");
    return fromFile({ ...applyOps(doc, [
      { type: "setRuns", blockId: one!.id, runs: [{ text: "How: methods", style: one!.runs[0]!.style }] },
      { type: "removeBlock", blockId: three!.id },
      { type: "insertRuns", at: { blockId: id, offset: 7 }, runs: [{ text: "1", style: { ...DEFAULT_CHAR_STYLE, ...note } }] },
    ]), footnotes: { n: [p("note", "A note")] } });
  };

  it("may differ from the headings as the file had it", async () => {
    const doc = await different();
    expect(contents(doc)).toEqual(["1 How: methods", "2 Results"]);
    expect(outdatedIn(doc)).toBeNull();
    const now = update(say(doc, "Results", "Findings"));
    expect(contents(now)).toEqual(["1 How: methods", "2 Findings"]); // the rest stays, and no number of a note
    expect(contents(update(say(now, "Methods", "Material")))).toEqual(["1 Material", "2 Findings"]);
  });

  it("are listed anew with \"Everything\" only when nothing has changed since, and it is known before", async () => {
    const doc = await different();
    const renamed = say(doc, "Results", "Findings");
    expect(anew(renamed)).toBe(false);
    expect(contents(everything(renamed))).toEqual(["1 How: methods", "2 Findings"]);
    expect(anew(doc)).toBe(true);
    expect(contents(everything(doc))).toEqual(["1 Methods", "2 Results", "1 Summary"]);
    expect(anew(everything(doc))).toBe(false);
  });

  it("stay so in a document they are put into", async () => {
    const doc = await different();
    const { doc: merged } = mergeDocuments({ ...made(), blocks: [p("a", "A")], tocs: undefined } as unknown as Document, doc);
    expect(contents(merged)).toEqual(["1 How: methods", "2 Results"]);
    expect(outdatedIn(merged)).toBeNull();
  });

  it("read before this was noted are left alone", async () => {
    const doc = await different();
    const old = { ...doc, blocks: doc.blocks.map((b) => (b.kind === "paragraph" ? { ...b, style: { ...b.style, carried: undefined } } : b)) } as Document;
    const renamed = say(old, "Results", "Findings");
    expect(outdatedIn(renamed)).toBeNull();
    expect(anew(renamed)).toBe(true); // all that is left is to list them anew
    expect(contents(everything(renamed))).toEqual(["1 Methods", "2 Findings", "1 Summary"]);
  });
});

describe("lists from a file, after an update", () => {
  const add = (doc: Document): Document => applyOps(doc, [{ type: "insertBlock", index: doc.blocks.length - 1, block: p("new", "Outlook", "Heading1") }]);

  it("notice a new heading when the first line is gone, with its heading or by hand", async () => {
    const doc = await fromFile();
    const updated = update(applyOps(doc, [{ type: "removeBlock", blockId: find(doc, "Methods").id }]));
    const byHand = applyOps(doc, [{ type: "removeBlock", blockId: doc.blocks.find(isContentsEntry)!.id }]);
    expect(outdatedIn(updated)).toBeNull();
    expect(contents(update(add(updated)))).toEqual(["2 Results", "1 Summary", "1 Outlook"]);
    expect(contents(update(add(byHand)))).toEqual(["1 Methods", "2 Results", "1 Summary", "1 Outlook"]); // its heading is still there
  });

  it("notice a heading that is renamed again, also back", async () => {
    let doc = await fromFile();
    for (const [was, is] of [["Results", "Findings"], ["Findings", "Results"], ["Results", "Findings"]] as const) {
      doc = reload(say(doc, was, is));
      expect(outdatedIn(doc)).toMatchObject({ contents: true });
      doc = update(doc);
      expect(contents(doc)).toEqual(["1 Methods", `2 ${is}`, "1 Summary"]);
      expect(outdatedIn(doc)).toBeNull();
    }
  });

  it("came with a file also when their lines have no links", async () => {
    const start = made();
    const [one] = start.blocks.filter(isContentsEntry);
    const files = unzipSync((await runExport(applyOps(start, [{ type: "setRuns", blockId: one!.id, runs: [{ text: "How: methods", style: one!.runs[0]!.style }] }]), "docx", {})).bytes);
    const xml = strFromU8(files["word/document.xml"]!).replace(/<\/?w:hyperlink\b[^>]*>/g, "").replaceAll(" \\h", "");
    const doc = reload(runImport(zipSync({ ...files, "word/document.xml": strToU8(xml) })).doc);
    expect(doc.blocks.filter(isContentsEntry).flatMap((e) => e.runs.map((r) => r.style.link))).toEqual([undefined, undefined, undefined]);
    expect(outdatedIn(doc)).toBeNull();
    const now = update(say(doc, "Results", "Findings"));
    expect(contents(now)).toEqual(["1 How: methods", "2 Findings", "1 Summary"]);
    expect(outdatedIn(say(now, "Findings", "Results"))).toMatchObject({ contents: true });
  });
});

describe("contents made here", () => {
  it("are put in the order of the headings, and take their level", () => {
    const doc = made();
    const three = find(doc, "Summary");
    const moved = applyOps(doc, [{ type: "removeBlock", blockId: three.id }, { type: "insertBlock", index: doc.blocks.indexOf(find(doc, "Methods")), block: { ...three, style: { ...three.style, namedStyle: "Heading2" } } }]);
    expect(outdatedIn(moved)).toMatchObject({ contents: true });
    expect(contents(update(moved))).toEqual(["2 Summary", "1 Methods", "2 Results"]);
    expect(outdatedIn(update(moved))).toBeNull();
  });
});
