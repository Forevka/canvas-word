// Captions, lists of them, cross-references and numbered headings in a .docx: as fields
// that Word keeps up to date, with what they read now as their results.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Block, Document, EquationBlock, Paragraph, ReferenceTarget } from "@cw/shared";
import {
  applyOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, headingNumberingOf, listMarkers, makeDefaultStylesheet, referenceTargets, resolveReferences, textOfRuns,
} from "@cw/shared";
import { createLayoutEngine } from "../../layout/engine";
import { parseMathml } from "../../mathml/parse";
import {
  insertCaptionCmd, insertCaptionListCmd, insertCrossReferenceCmd, numberEquationCmd, setHeadingNumberingCmd, updateCaptionListsCmd,
} from "../../editor/referenceCommands";
import { insertTocCmd } from "../../editor/commands";
import type { Command } from "../../editor/state";
import { makeDocx, PNG_1PX, REL_TYPES, relsXml, simpleDocx, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const para = (id: string, text: string, namedStyle?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }],
  style: { ...DEFAULT_PARA_STYLE, ...(namedStyle ? { namedStyle } : {}) },
});
const image = (id: string): Block => ({ kind: "image", id, revision: 0, src: "blob:test", widthPx: 200, heightPx: 100, align: "center" });
const equation = (id: string): EquationBlock => ({
  kind: "equation", id, revision: 0, align: "center", equation: { ...parseMathml("<math><mi>x</mi></math>"), display: true },
});
const document = (...blocks: Block[]): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
  blocks, stylesheet: makeDefaultStylesheet(),
});
const run = (doc: Document, cmd: Command, blockId = doc.blocks[0]!.id, offset = 0): Document => {
  const t = cmd({ doc, selection: { anchor: { blockId, offset }, focus: { blockId, offset } } });
  if (!t) throw new Error("nothing to do");
  return applyOps(doc, t.ops);
};
const read = (doc: Document): string[] => {
  const lines = (blocks: Block[]): string[] =>
    blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => lines(c.blocks))) : [`<${b.kind}>`]));
  return lines(resolveReferences(doc).doc.blocks);
};
const find = (doc: Document, text: string): ReferenceTarget => referenceTargets(doc).find((t) => t.text.includes(text))!;

const exported = async (doc: Document): Promise<{ bytes: Uint8Array; part: (name: string) => string }> => {
  const { bytes } = await runExport(doc, "docx", { "blob:test": PNG_1PX });
  const parts = unzipSync(bytes);
  return { bytes, part: (name) => strFromU8(parts[`word/${name}.xml`]!) };
};
/** The fields of a part: instruction and result, nested ones on their own. */
const fieldsIn = (xml: string): [string, string][] => {
  const out: [string, string][] = [];
  const open: { instr: string; result: string; inResult: boolean }[] = [];
  for (const [, type, instr, text] of xml.matchAll(/w:fldCharType="(\w+)"|<w:instrText[^>]*>([^<]*)<|<w:t(?: [^>]*)?>([^<]*)</g)) {
    if (type === "begin") open.push({ instr: "", result: "", inResult: false });
    else if (type === "separate") open.at(-1)!.inResult = true;
    else if (type === "end") {
      const f = open.pop()!;
      out.push([f.instr.replace(/&quot;/g, '"').trim(), f.result]);
    } else if (instr !== undefined) open.at(-1)!.instr += instr;
    else for (const f of open) if (f.inResult) f.result += text;
  }
  return out;
};

describe("a caption", () => {
  const bridge = (): Document => {
    let doc = document(image("a"), para("m", "between"), image("b"), para("z", "See "));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Tower" }, "b"));
    // This one comes first, so the other's stored number is out of date.
    return run(doc, insertCaptionCmd({ label: "Figure", text: "Bridge" }, "a"));
  };

  it("is written with its number now, and is alive when read again", async () => {
    const { bytes, part } = await exported(bridge());
    expect(fieldsIn(part("document"))).toEqual([["SEQ Figure \\* ARABIC", "1"], ["SEQ Figure \\* ARABIC", "2"]]);
    expect(part("styles")).toMatch(/w:styleId="Caption"[^>]*><w:name w:val="caption"\/>/);

    const back = runImport(bytes).doc;
    expect(read(back).filter(Boolean)).toEqual(["<image>", "Figure 1: Bridge", "between", "<image>", "Figure 2: Tower", "See "]);
    const third = run(back, insertCaptionCmd({ label: "Figure", text: "New", position: "above" }, back.blocks.find((b) => b.kind === "image")!.id));
    expect(read(third).filter((t) => t.startsWith("Figure"))).toEqual(["Figure 1: New", "Figure 2: Bridge", "Figure 3: Tower"]);
  });

  it("stays with what it belongs to in Word too", async () => {
    let doc = document(image("a"), { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c1", blocks: [para("x", "x")] }] }, { cells: [{ id: "c2", blocks: [para("y", "y")] }] }] }, para("z", ""));
    doc = run(doc, insertCaptionCmd({ label: "Figure" }, "a"));
    doc = run(doc, insertCaptionCmd({ label: "Table", position: "below" }, "t"));
    const xml = (await exported(doc)).part("document");
    expect(xml).toMatch(/<w:p><w:pPr><w:keepNext\/>(?:(?!<\/w:p>).)*<w:drawing>/);
    const rows = [...xml.matchAll(/<w:tr>.*?<\/w:tr>/g)].map((m) => m[0].includes("<w:keepNext/>"));
    expect(rows).toEqual([false, true]);
  });

  it("can have the number of its chapter", async () => {
    let doc = document(para("h", "Methods", "Heading1"), image("a"), para("z", ""));
    doc = run(doc, setHeadingNumberingCmd("decimal"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Setup", chapterLevel: 1 }, "a"));
    const { bytes, part } = await exported(doc);
    expect(fieldsIn(part("document"))).toEqual([["STYLEREF 1 \\s", "1"], ["SEQ Figure \\* ARABIC \\s 1", "1"]]);
    const back = runImport(bytes).doc;
    expect(read(back).filter(Boolean)).toEqual(["Methods", "<image>", "Figure 1-1: Setup"]);
    expect(Object.values(back.fields!).map((f) => f.spec?.type)).toEqual(["STYLEREF", "SEQ"]);
  });

  it("of an equation is in a table without borders, as before", async () => {
    const doc = run(document(equation("e"), para("z", "")), numberEquationCmd("e"));
    const { bytes, part } = await exported(doc);
    expect(fieldsIn(part("document"))).toEqual([["SEQ Equation \\* ARABIC", "1"]]);
    const back = runImport(bytes).doc;
    expect(read(back).filter(Boolean)).toEqual(["<equation>", "(1)"]);
    expect((await exported(back)).part("document")).toContain("<w:tcBorders/>");
  });
});

describe("lists", () => {
  it("of contents, figures and tables stand side by side", async () => {
    let doc = document(para("s", ""), para("l", "Lists"), para("h", "Methods", "Heading1"), image("a"), para("m", "x"), image("b"), para("z", ""));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Bridge" }, "a"));
    doc = run(doc, insertCaptionCmd({ label: "Table", text: "Costs", position: "below" }, "b"));
    doc = run(doc, insertCaptionListCmd("Table"), "l");
    doc = run(doc, insertCaptionListCmd("Figure"), "l");
    doc = run(doc, insertTocCmd(), "s");
    const { bytes, part } = await exported(doc);
    const lists = fieldsIn(part("document")).filter(([i]) => i.startsWith("TOC"));
    expect(lists.map(([i]) => i).sort()).toEqual(['TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Table"', 'TOC \\o "1-3" \\h \\z \\u'].sort());
    expect(lists.find(([i]) => i.includes("Figure"))![1]).toBe("Figure 1: Bridge1");

    const back = runImport(bytes).doc;
    expect(back.tocInstruction).toContain('\\o "1-3"');
    expect(Object.values(back.tocs!).map((t) => t.instruction.trim()).sort()).toEqual(['TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Table"']);
    const entries = back.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry ? [[textOfRuns(b.runs), b.style.tocEntry.tocId === undefined]] : []));
    expect(entries.sort()).toEqual([["Figure 1: Bridge", false], ["Methods", true], ["Table 1: Costs", false]]);
    // And again, the same.
    expect(fieldsIn((await exported(back)).part("document"))).toEqual(fieldsIn(part("document")));
  });

  it("that are empty are filled once there is a caption", async () => {
    const doc = run(document(para("l", ""), image("a"), para("z", "")), insertCaptionListCmd("Figure"));
    let back = runImport((await exported(doc)).bytes).doc;
    expect(back.blocks[0]).toMatchObject({ style: { tocEntry: { targetId: "", tocId: "toc1" } } });
    back = run(back, insertCaptionCmd({ label: "Figure", text: "Bridge" }, back.blocks.find((b) => b.kind === "image")!.id));
    back = run(back, updateCaptionListsCmd());
    expect(read(back)[0]).toBe("Figure 1: Bridge");
  });
});

describe("cross-references", () => {
  it("are fields that lead to hidden bookmarks", async () => {
    let doc = document(para("h", "Methods", "Heading1"), image("a"), para("z", "See "));
    doc = run(doc, setHeadingNumberingCmd("decimal"));
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Bridge" }, "a"));
    for (const [text, form] of [["Bridge", "labelAndNumber"], ["Bridge", "text"], ["Methods", "number"], ["Methods", "page"], ["Methods", "position"]] as const) {
      doc = run(doc, insertCrossReferenceCmd(find(doc, text), form), "z", 4);
    }
    const { bytes, part } = await exported(doc);
    const refs = fieldsIn(part("document")).filter(([i]) => /REF /.test(i)).map(([i, result]) => [i.replace(/_Ref\d+/, "_Ref"), result]);
    expect(refs.sort()).toEqual([
      ["PAGEREF _Ref \\h", "1"],
      ["REF _Ref \\h \\* CHARFORMAT", "Figure 1"],
      ["REF _Ref \\h \\* CHARFORMAT", "Figure 1: Bridge"],
      ["REF _Ref \\p \\h \\* CHARFORMAT", "above"],
      ["REF _Ref \\r \\h \\* CHARFORMAT", "1"],
    ].sort());

    let back = runImport(bytes).doc;
    const line = read(back).find((t) => t.startsWith("See"));
    expect(line).toBe(read(doc).find((t) => t.startsWith("See")));
    // They still follow.
    const picture = back.blocks.find((b) => b.kind === "image")!.id;
    const added: Block = { ...image("n") };
    back = applyOps(back, [{ type: "insertBlock", index: back.blocks.findIndex((b) => b.id === picture), block: added }]);
    back = run(back, insertCaptionCmd({ label: "Figure" }, "n"));
    expect(read(back).find((t) => t.startsWith("See"))).toContain("Figure 2: Bridge");
  });

  it("look like the text around them, not like the caption, once Word updates them", async () => {
    let doc = document(image("a"), para("z", "See "));
    (doc.blocks[1] as Paragraph).runs[0]!.style.fontSizePx = 32;
    doc = run(doc, insertCaptionCmd({ label: "Figure", text: "Bridge" }, "a"));
    doc = run(doc, insertCrossReferenceCmd(find(doc, "Bridge"), "labelAndNumber"), "z", 4);
    const first = (await exported(doc)).bytes;
    for (const bytes of [first, (await exported(runImport(first).doc)).bytes]) {
      const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
      // Word takes the look of the instruction's first letter.
      expect(xml).toMatch(/<w:r><w:rPr>(?:(?!<\/w:rPr>).)*<w:sz w:val="48"\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:instrText [^>]*> REF _Ref\d+ \\h \\\* CHARFORMAT </);
    }
    // One that says itself how it is to look is left as it is.
    const own = runImport(simpleDocx(`<w:p>${["begin", "", "separate", "end"].map((t) => `<w:r>${t ? `<w:fldChar w:fldCharType="${t}"/>` : '<w:instrText xml:space="preserve"> REF x \\* MERGEFORMAT </w:instrText>'}</w:r>${t === "separate" ? "<w:r><w:t>it</w:t></w:r>" : ""}`).join("")}</w:p>`)).doc;
    expect(fieldsIn((await exported(own)).part("document"))).toEqual([["REF x \\* MERGEFORMAT", "it"]]);
  });

  it("lead to all of their paragraph as it is now, whatever end is stored", async () => {
    let doc = document(para("h", "Methods", "Heading1"), para("z", "See "));
    doc = run(doc, insertCrossReferenceCmd(find(doc, "Methods"), "text"), "z", 4);
    const [name, range] = Object.entries(doc.bookmarks!)[0]!;
    for (const end of [range.end, range.start, { blockId: "h", offset: 3 }, { blockId: "z", offset: 2 }, { blockId: "gone", offset: 9 }]) {
      const { bytes, part } = await exported({ ...doc, bookmarks: { [name]: { ...range, end } } });
      expect(part("document"), JSON.stringify(end)).toMatch(new RegExp(`w:name="${name}"/>(<w:r>(?:(?!</?w:p>).)*)Methods</w:t></w:r><w:bookmarkEnd`));
      expect(read(runImport(bytes).doc)).toEqual(["Methods", "See Methods"]);
    }
  });

  it("show the same after an older version has written their instruction", async () => {
    let doc = run(document(para("h", "Methods", "Heading1"), para("z", "See ")), setHeadingNumberingCmd("decimal"));
    doc = run(doc, insertCrossReferenceCmd(find(doc, "Methods"), "number"), "z", 4);
    const [id, def] = Object.entries(doc.fields!)[0]!;
    const spec = def.spec as { bookmark: string };
    doc = applyOps(doc, [{ type: "setField", id, def: { ...def, instruction: ` REF ${spec.bookmark} \\h ` } }]);
    const { bytes, part } = await exported(doc);
    expect(fieldsIn(part("document"))[0]![0]).toMatch(/^REF _Ref\S+ .*\\[nrw]/);
    expect(read(runImport(bytes).doc)).toEqual(read(doc));
  });

  it("to what isn't there keep the text that they came with", () => {
    const f = (instr: string, result: string): string =>
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const doc = runImport(simpleDocx(`<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>${f("REF _Ref1234 \\h", "Figure 9")}</w:p>`)).doc;
    expect(read(doc)).toEqual(["See Figure 9"]);
    expect(Object.values(doc.fields!)).toMatchObject([{ instruction: " REF _Ref1234 \\h ", name: "REF" }]);
  });
});

describe("a file from Word", () => {
  const numbering =
    `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>` +
    ["%1", "%1.%2", "%1.%2.%3"].map((t, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${i < 2 ? `<w:pStyle w:val="Heading${i + 1}"/>` : ""}<w:lvlText w:val="${t}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr></w:lvl>`).join("") +
    `</w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const styles = stylesPartXml(
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Beschriftung"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style>`,
  );
  const p = (style: string, inner: string): string => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${inner}</w:p>`;
  const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const simple = (instr: string, result: string): string => `<w:fldSimple w:instr=" ${instr} ">${t(result)}</w:fldSimple>`;
  const body =
    p("Heading1", t("One")) + p("Heading2", `<w:bookmarkStart w:id="1" w:name="_Ref500"/>${t("Aims")}<w:bookmarkEnd w:id="1"/>`) +
    p("Beschriftung", `<w:bookmarkStart w:id="2" w:name="_Ref501"/>${t("Abbildung ")}${simple("SEQ Abbildung \\* ARABIC", "1")}<w:bookmarkEnd w:id="2"/>${t(" Bridge")}`) +
    p("Beschriftung", t("Abbildung ") + simple("SEQ Abbildung \\* ARABIC", "2") + t(" Tower")) +
    p("Normal", t("See ") + simple("REF _Ref501 \\h", "Abbildung 1") + t(" in ") + simple("REF _Ref500 \\r \\h", "1.1") + t(", ") + simple("REF _Ref500 \\h", "Aims"));
  const word = makeDocx({
    "word/document.xml": `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
    "word/styles.xml": styles, "word/numbering.xml": numbering,
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }]),
  });

  it("has live captions, references and heading numbers", () => {
    const doc = runImport(word).doc;
    expect(read(doc)).toEqual(["One", "Aims", "Abbildung 1 Bridge", "Abbildung 2 Tower", "See Abbildung 1 in 1.1, Aims"]);
    expect(doc.bookmarks).toMatchObject({ _Ref500: { whole: true }, _Ref501: { end: { offset: 11 } } });
    expect(doc.bookmarks!["_Ref501"]!.whole).toBeUndefined();
    expect([...listMarkers(doc).values()]).toEqual(["1", "1.1"]);
    // A heading before and a caption before.
    const first = doc.blocks[0]!.id;
    const more = applyOps(run(doc, insertCaptionCmd({ label: "Abbildung" }), first, 3), [
      { type: "insertBlock", index: 0, block: { ...structuredClone(doc.blocks[0] as Paragraph), id: "new" } },
    ]);
    expect(read(more).at(-1)).toBe("See Abbildung 2 in 2.1, Aims");
  });

  it("keeps its numbered heading styles, and Word's link between style and level", async () => {
    const doc = runImport(word).doc;
    expect(headingNumberingOf(doc)).toBe("decimal");
    const [one, two] = ["Heading1", "Heading2"].map((id) => doc.stylesheet!.styles.find((s) => s.id === id)!.para);
    expect([one!.list?.level, two!.list?.level]).toEqual([0, 1]);
    const { bytes, part } = await exported(doc);
    expect([...part("numbering").matchAll(/<w:pStyle w:val="(\w+)"\/>/g)].map((m) => m[1])).toEqual(["Heading1", "Heading2"]);
    expect([...part("styles").matchAll(/<w:numPr><w:ilvl w:val="(\d)"\/><w:numId w:val="1"\/><\/w:numPr>/g)].map((m) => m[1])).toEqual(["0", "1"]);
    expect(runImport(bytes).doc.stylesheet!.styles.find((s) => s.id === "Heading2")!.para).toEqual({ ...two, list: { listId: "1", level: 1 } });
  });

  it("looks the same after the trip", async () => {
    const left = (doc: Document): number[] => {
      const engine = createLayoutEngine();
      return engine.layout(doc).pages[0]!.blocks.map((b) => Math.round(b.x + (b.lines?.[0]?.fragments[0]?.x ?? 0)));
    };
    const doc = runImport(word).doc;
    expect(left(runImport((await exported(doc)).bytes).doc)).toEqual(left(doc));
  });
});

describe("numbered headings", () => {
  it.each(["decimal", "outline", "chapter"] as const)("(%s) are a multilevel list tied to the styles", async (kind) => {
    const doc = run(document(para("a", "One", "Heading1"), para("b", "Aims", "Heading2")), setHeadingNumberingCmd(kind));
    const { bytes, part } = await exported(doc);
    expect(part("numbering")).toMatch(/<w:multiLevelType w:val="multilevel"\/>/);
    expect(part("numbering").match(/<w:pStyle /g)!.length).toBeGreaterThanOrEqual(2);
    const back = runImport(bytes).doc;
    expect(headingNumberingOf(back)).toBe(kind);
    expect([...listMarkers(back).values()]).toEqual([...listMarkers(doc).values()]);
  });

  it("and any other style with a list keep it", async () => {
    const doc = document(para("a", "Bring a pen", "Todo"));
    doc.lists = { l: { id: "l", levels: [{ format: "bullet", text: "•", indentLeftPx: 48, hangingPx: 24, start: 1 }] } };
    doc.stylesheet!.styles.push({ id: "Todo", name: "To do", type: "paragraph", basedOn: "Normal", char: {}, para: { list: { listId: "l", level: 0 } } });
    const { bytes, part } = await exported(doc);
    expect(part("styles")).toMatch(/w:styleId="Todo">(?:(?!<\/w:style>).)*<w:numPr><w:ilvl w:val="0"\/><w:numId w:val="1"\/><\/w:numPr>/);
    const back = runImport(bytes).doc;
    expect(back.stylesheet!.styles.find((s) => s.id === "Todo")!.para.list).toEqual({ listId: "1", level: 0 });
    expect((back.blocks[0] as Paragraph).style.list).toEqual({ listId: "1", level: 0 });
  });

  it("that were switched off leave nothing behind", async () => {
    let doc = run(document(para("a", "One", "Heading1")), setHeadingNumberingCmd("decimal"));
    doc = run(doc, setHeadingNumberingCmd("none"));
    const { part } = await exported(doc);
    expect(part("styles")).not.toContain("w:numPr");
    expect(part("document")).not.toContain("w:numId w:val=\"1\"");
  });
});
