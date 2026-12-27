import { describe, expect, it } from "vitest";
import type { Document, Paragraph } from "@cw/shared";
import { applyOp, fillDocument, textOfRuns } from "@cw/shared";
import { runImport } from "../import/docx/pipeline";
import { rangeToClipboard } from "../input/clipboard";
import { readPasted } from "../input/pasteHtml";
import { dom } from "../input/test-dom";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, simpleDocx, styledDocx, stylesPartXml } from "../import/docx/fixture";
import { parseOoxmlFragment } from "../import/docx/fragment";
import { deleteBackward, deleteForward, editFieldCmd, fieldAtBlock, insertFieldCmd, insertText, insertTocCmd, replaceFieldResultCmd, setTocSwitchesCmd, updateTocFieldCmd } from "./commands";
import { insertPasted } from "./paste";
import type { EditorState } from "./state";

const fld = (t: string): string => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`;
const instr = (s: string): string => `<w:r><w:instrText xml:space="preserve">${s}</w:instrText></w:r>`;
const txt = (s: string): string => `<w:r><w:t>${s}</w:t></w:r>`;

const apply = (state: EditorState, cmd: ReturnType<typeof replaceFieldResultCmd>): Document => {
  const trn = cmd(state);
  if (!trn) throw new Error("no transaction");
  let doc = state.doc;
  for (const op of trn.ops) doc = applyOp(doc, op).doc;
  return doc;
};

const customFieldDoc = (): Document =>
  runImport(
    simpleDocx(
      `<w:p>${txt("Intro")}</w:p>` +
        `<w:p>${fld("begin")}${instr(' MYCHART "x" ')}${fld("separate")}${txt("[old]")}${fld("end")}</w:p>` +
        `<w:p>${txt("Outro")}</w:p>`,
    ),
  ).doc;

describe("parseOoxmlFragment", () => {
  it("parses a fragment of paragraphs + a table into blocks", () => {
    const blocks = parseOoxmlFragment(
      `<w:p>${txt("A")}</w:p>` +
        `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:p>${txt("cell")}</w:p></w:tc></w:tr></w:tbl>` +
        `<w:p>${txt("B")}</w:p>`,
    );
    expect(blocks.map((b) => b.kind)).toEqual(["paragraph", "table", "paragraph"]);
  });
});

describe("fieldAtBlock", () => {
  it("classifies custom-field blocks and ignores plain ones", () => {
    const doc = customFieldDoc();
    const fieldPara = doc.blocks.find((b): b is Paragraph => b.kind === "paragraph" && !!b.fieldId)!;
    const at = fieldAtBlock(doc, fieldPara.id);
    expect(at).toEqual({ kind: "custom", def: doc.fields![fieldPara.fieldId!] });

    const plain = doc.blocks.find((b): b is Paragraph => b.kind === "paragraph" && !b.fieldId)!;
    expect(fieldAtBlock(doc, plain.id)).toBeNull();
  });
});

describe("replaceFieldResultCmd", () => {
  it("swaps the field result, re-stamps fieldId, and keeps the field definition", () => {
    const doc = customFieldDoc();
    const fieldId = Object.keys(doc.fields!)[0]!;
    const fresh = parseOoxmlFragment(`<w:p>${txt("New A")}</w:p><w:p>${txt("New B")}</w:p>`);

    const out = apply({ doc, selection: null }, replaceFieldResultCmd(fieldId, fresh));

    // Definition preserved.
    expect(out.fields![fieldId]!.instruction).toBe(' MYCHART "x" ');
    // The result region is now the two new paragraphs, both tagged, in place.
    const tagged = out.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && b.fieldId === fieldId);
    expect(tagged.map((p) => p.runs.map((r) => r.text).join(""))).toEqual(["New A", "New B"]);
    // Surrounding content untouched and order preserved.
    const allText = out.blocks.map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : "")).filter(Boolean);
    expect(allText).toEqual(["Intro", "New A", "New B", "Outro"]);
  });

  it("accepts a full .docx result (with an image) — blocks splice in, image tagged", () => {
    // A full document.docx is how a resolver passes images/rich content: imported
    // via the normal pipeline (here runImport, the core importDocx wraps) → blocks.
    const imageDocx = makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(`<w:p><w:r>${drawingXml("rId1", 914400, 914400)}</w:r></w:p>`),
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/image1.png" }]),
      "word/media/image1.png": PNG_1PX,
    });
    const fresh = runImport(imageDocx, undefined, { collectMediaBytes: true }).doc.blocks;
    expect(fresh.some((b) => b.kind === "image")).toBe(true);

    const doc = customFieldDoc();
    const fieldId = Object.keys(doc.fields!)[0]!;
    const out = apply({ doc, selection: null }, replaceFieldResultCmd(fieldId, fresh));
    const img = out.blocks.find((b) => b.kind === "image");
    expect(img).toBeDefined();
    expect(img!.fieldId).toBe(fieldId); // image carries field membership
    expect(out.fields![fieldId]!.name).toBe("MYCHART"); // definition intact
  });
});

describe("updateTocFieldCmd (Word F9) preserves the imported TOC look", () => {
  // A real imported TOC: flattened entries (styled distinctively) + headings with
  // _Toc bookmarks. Regenerating must NOT inject a "Table of Contents" title and
  // must keep the entries' own styling — not the editor's Georgia defaults.
  const entry = (anchor: string, label: string, page: string): string =>
    `<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="30"/></w:rPr></w:pPr>` +
    `<w:hyperlink w:anchor="${anchor}"><w:r><w:rPr><w:rFonts w:ascii="Verdana"/><w:sz w:val="30"/></w:rPr><w:t>${label}</w:t></w:r>` +
    `<w:r><w:tab/></w:r><w:r><w:t>${page}</w:t></w:r></w:hyperlink></w:p>`;
  const head = (anchor: string, label: string): string => {
    const id = anchor.replace(/\D/g, "");
    return `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${anchor}"/>` +
      `<w:r><w:t>${label}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`;
  };

  const apply2 = (state: EditorState, cmd: ReturnType<typeof updateTocFieldCmd>): Document => {
    const trn = cmd(state);
    if (!trn) throw new Error("no transaction");
    let doc = state.doc;
    for (const op of trn.ops) doc = applyOp(doc, op).doc;
    return doc;
  };

  it("adds no title and keeps the entry font (15px = sz 30)", () => {
    const body =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      entry("_Toc1", "Chapter One", "3") +
      entry("_Toc2", "Chapter Two", "5") +
      head("_Toc1", "Chapter One") +
      head("_Toc2", "Chapter Two");
    const doc = runImport(simpleDocx(body)).doc;
    expect(doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry).length).toBe(2);

    const out = apply2({ doc, selection: null }, updateTocFieldCmd());
    const ps = out.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
    // No injected "Table of Contents" title.
    expect(ps.some((p) => p.style.namedStyle === "tocTitle" || p.runs.map((r) => r.text).join("") === "Table of Contents")).toBe(false);
    // Entries preserved with their imported font (Verdana, 15px), not Georgia.
    const tocEntries = ps.filter((p) => p.style.tocEntry);
    expect(tocEntries.length).toBe(2);
    expect(tocEntries[0]!.runs[0]!.style.fontFamily).toContain("Verdana");
    expect(tocEntries[0]!.runs[0]!.style.fontSizePx).toBe(20); // sz 30 = 15pt = 20px (preserved, not the 14px default)
    expect(tocEntries[0]!.runs[0]!.style.link).toBeUndefined(); // stale #anchor stripped
  });

  it("strips the hyperlink underline + blue + rStyle from regenerated entries (no underscored links)", () => {
    // Word styles TOC entries with the "Hyperlink" character style (underline + blue),
    // applied via BOTH a `w:rStyle` reference (→ CharStyle.charStyleId) and the direct
    // formatting it resolves to, plus the internal `\l` link. Regenerating used to
    // sample that look verbatim, so an updated TOC read as underlined blue links — and a
    // retained charStyleId would re-emit `w:rStyle` on export so Word reapplies it. The
    // link, its underline/colour, AND the style reference must all be dropped.
    const styles = stylesPartXml(
      `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>` +
        `<w:rPr><w:u w:val="single"/><w:color w:val="0563C1"/></w:rPr></w:style>`,
    );
    const linkEntry = (anchor: string, label: string, page: string): string =>
      `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>` +
      `<w:hyperlink w:anchor="${anchor}"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:u w:val="single"/><w:color w:val="0563C1"/></w:rPr><w:t>${label}</w:t></w:r>` +
      `<w:r><w:tab/></w:r><w:r><w:t>${page}</w:t></w:r></w:hyperlink></w:p>`;
    const body =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      linkEntry("_Toc1", "Chapter One", "3") +
      linkEntry("_Toc2", "Chapter Two", "5") +
      head("_Toc1", "Chapter One") +
      head("_Toc2", "Chapter Two");
    const doc = runImport(styledDocx(body, styles)).doc;
    // Imported entries carry the hyperlink look — direct formatting AND the style ref.
    const imported = doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry);
    expect(imported[0]!.runs[0]!.style.underline).toBe(true);
    expect(imported[0]!.runs[0]!.style.color.toLowerCase()).toBe("#0563c1");
    expect(imported[0]!.runs[0]!.style.charStyleId).toBe("Hyperlink");

    const out = apply2({ doc, selection: null }, updateTocFieldCmd());
    const regenerated = out.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry);
    expect(regenerated.length).toBe(2);
    for (const e of regenerated) {
      expect(e.runs[0]!.style.underline).toBe(false); // no underline
      expect(e.runs[0]!.style.color.toLowerCase()).not.toBe("#0563c1"); // not the hyperlink blue
      expect(e.runs[0]!.style.link).toBeUndefined(); // no per-run link
      expect(e.runs[0]!.style.charStyleId).toBeUndefined(); // no "Hyperlink" rStyle reference
    }
  });

  it("the ribbon insert/update (insertTocCmd, no opts) also preserves the look", () => {
    // Regression: the ribbon "Insert / update table of contents" button calls
    // insertTocCmd() with NO options. Regenerating an existing imported TOC must
    // preserve its title presence + entry styling, not clobber it with the editor
    // defaults — the same fix the context-menu "Update Field (TOC)" already had.
    const body =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      entry("_Toc1", "Chapter One", "3") +
      entry("_Toc2", "Chapter Two", "5") +
      head("_Toc1", "Chapter One") +
      head("_Toc2", "Chapter Two");
    const doc = runImport(simpleDocx(body)).doc;

    const out = apply2({ doc, selection: null }, insertTocCmd());
    const ps = out.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
    expect(ps.some((p) => p.style.namedStyle === "tocTitle" || p.runs.map((r) => r.text).join("") === "Table of Contents")).toBe(false);
    const tocEntries = ps.filter((p) => p.style.tocEntry);
    expect(tocEntries.length).toBe(2);
    expect(tocEntries[0]!.runs[0]!.style.fontFamily).toContain("Verdana");
    expect(tocEntries[0]!.runs[0]!.style.fontSizePx).toBe(20); // preserved, not the 14px default
  });

  it("updating a table of contents keeps the breaks around it, once", () => {
    const body =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      entry("_Toc1", "Chapter One", "3") + entry("_Toc2", "Chapter Two", "5") +
      head("_Toc1", "Chapter One") + head("_Toc2", "Chapter Two");
    const doc = runImport(simpleDocx(body)).doc;
    const entries = (d: typeof doc): Paragraph[] => d.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry);
    entries(doc)[0]!.style.pageBreakBefore = true;
    entries(doc)[1]!.style.sectionBreak = { type: "nextPage", props: { pageNumberStart: 1 } };
    const out = entries(apply2({ doc, selection: null }, updateTocFieldCmd()));
    expect(out.map((p) => !!p.style.pageBreakBefore)).toEqual([true, false]);
    expect(out.map((p) => p.style.sectionBreak?.props.pageNumberStart)).toEqual([undefined, 1]);
  });

  it("setTocSwitchesCmd persists the new instruction and regenerates honoring the \\o range", () => {
    const headLvl = (anchor: string, label: string, lvl: number): string => {
      const id = anchor.replace(/\D/g, "");
      return `<w:p><w:pPr><w:pStyle w:val="Heading${lvl}"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${anchor}"/>` +
        `<w:r><w:t>${label}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`;
    };
    const body =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>` +
      entry("_Toc1", "Alpha", "1") +
      headLvl("_Toc1", "Alpha", 1) +
      headLvl("_Toc2", "Beta", 2) +
      headLvl("_Toc3", "Gamma", 3);
    const doc = runImport(simpleDocx(body)).doc;

    // Narrow to levels 1-2 and add \z: Gamma (level 3) must drop out.
    const out = apply2({ doc, selection: null }, setTocSwitchesCmd({
      outlineRange: { from: 1, to: 2 }, useOutlineLevels: false, hyperlinks: true, hideInWeb: true,
    }));
    expect(out.tocInstruction).toBe(' TOC \\o "1-2" \\h \\z ');
    const labels = out.blocks
      .filter((b): b is Paragraph => b.kind === "paragraph" && !!b.style.tocEntry)
      .map((p) => p.runs.map((r) => r.text).join(""));
    expect(labels).toEqual(["Alpha", "Beta"]); // Gamma (level 3) excluded by the narrowed range
  });
});

describe("insertFieldCmd / editFieldCmd (inline built-in fields)", () => {
  const para0 = (doc: Document): Paragraph => doc.blocks.find((b): b is Paragraph => b.kind === "paragraph")!;
  const helloDoc = (): Document => runImport(simpleDocx(`<w:p>${txt("Hello")}</w:p>`)).doc;
  const caretEnd = (doc: Document) => {
    const pid = para0(doc).id;
    return { anchor: { blockId: pid, offset: 5 }, focus: { blockId: pid, offset: 5 } };
  };

  it("PAGE inserts a fieldId-tagged {page} run and registers a builtin def", () => {
    const doc = helloDoc();
    const out = apply({ doc, selection: caretEnd(doc) }, insertFieldCmd({ type: "PAGE" }));
    const r = para0(out).runs.find((x) => x.text === "{page}");
    expect(r?.style.fieldId).toBeDefined();
    const def = out.fields?.[r!.style.fieldId!];
    expect(def?.kind).toBe("builtin");
    expect(def?.name).toBe("PAGE");
    expect(def?.instruction).toContain("PAGE");
  });

  it("DATE materializes formatted text tagged with the field id", () => {
    const doc = helloDoc();
    const out = apply({ doc, selection: caretEnd(doc) }, insertFieldCmd({ type: "DATE", format: "yyyy" }));
    const yr = String(new Date().getFullYear());
    expect(para0(out).runs.find((x) => x.text === yr)?.style.fieldId).toBeDefined();
  });

  it("IF inserts the chosen rich branch as the result", () => {
    const doc = helloDoc();
    const ifSpec = { type: "IF" as const, operandA: "2", op: ">" as const, operandB: "1", trueRuns: [{ text: "BIG", style: para0(doc).runs[0]!.style }], falseRuns: [{ text: "small", style: para0(doc).runs[0]!.style }] };
    const out = apply({ doc, selection: caretEnd(doc) }, insertFieldCmd(ifSpec));
    expect(para0(out).runs.some((x) => x.text === "BIG" && x.style.fieldId)).toBe(true);
  });

  it("editFieldCmd changes a PAGE field's format to roman in place", () => {
    const doc = helloDoc();
    const doc1 = apply({ doc, selection: caretEnd(doc) }, insertFieldCmd({ type: "PAGE" }));
    const fid = para0(doc1).runs.find((x) => x.text === "{page}")!.style.fieldId!;
    const doc2 = apply({ doc: doc1, selection: null }, editFieldCmd(fid, { type: "PAGE", numFmt: "roman" }));
    expect(para0(doc2).runs.some((x) => x.text === "{page:roman}" && x.style.fieldId === fid)).toBe(true);
    expect(doc2.fields?.[fid]?.instruction).toContain("roman");
  });

  describe("a merge field", () => {
    const start = helloDoc();
    const doc = apply({ doc: start, selection: caretEnd(start) }, insertFieldCmd({ type: "MERGEFIELD", name: "First_Name" }));
    const { id } = para0(doc);
    const end = textOfRuns(para0(doc).runs).length;
    const at = (offset: number, to = offset): EditorState => ({ doc, selection: { anchor: { blockId: id, offset }, focus: { blockId: id, offset: to } } });
    const parts = (d: Document): [string, boolean][] => para0(d).runs.map((r) => [r.text, r.style.fieldId !== undefined]);

    it("isn't made longer by what is typed beside it or in it", () => {
      expect(parts(doc)).toEqual([["Hello", false], ["«First Name»", true]]);
      expect(parts(apply(at(end), insertText(", ")))).toEqual([["Hello", false], ["«First Name»", true], [", ", false]]);
      expect(parts(apply(at(end - 3), insertText("!")))).toEqual([["Hello", false], ["«First Name»", true], ["!", false]]);
      expect(parts(apply(at(5), insertText(" ")))).toEqual([["Hello ", false], ["«First Name»", true]]);
    });

    it("is still one after it was copied", () => {
      const { html } = rangeToClipboard(doc, [para0(doc)], { blockId: id, offset: 4 }, { blockId: id, offset: end });
      const pasted = apply(at(0), insertPasted(readPasted(dom(html), html)!));
      expect(parts(pasted)).toEqual([["o", false], ["«First Name»", true], ["Hello", false], ["«First Name»", true]]);
      expect(textOfRuns(para0(fillDocument(pasted, ["First Name"], ["Ada"])).runs)).toBe("oAdaHelloAda");
      expect(new Set(para0(pasted).runs.flatMap((r) => r.style.fieldId ?? [])).size).toBe(2);
    });

    it("goes as a whole", () => {
      for (const d of [apply(at(end), deleteBackward()), apply(at(5), deleteForward()), apply(at(8, end - 2), deleteBackward()), apply(at(8), deleteForward())]) expect(parts(d)).toEqual([["Hello", false]]);
      expect(parts(apply(at(3, 8), insertText("p")))).toEqual([["Help", false]]);
    });
  });
});
