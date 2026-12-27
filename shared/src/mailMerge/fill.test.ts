import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, Document, FieldDef, Paragraph, Run, TableBlock } from "../model/document";
import { resolveSections } from "../model/sections";
import { textOfRuns } from "../model/text";
import { parseFieldInstruction } from "../fields";
import { buildInstruction, evaluateField, parseFieldSpec } from "../fieldEval";
import { resolveReferences } from "../references";
import { combineLetters } from "./combine";
import { fillDocument, formatMergeValue, isMergeField, mergeFieldsOf } from "./fill";

const FIELDS = ["First Name", "Company", "Title", "Amount"];
const ADA = ["Ada", "", "Ms", "1500"];
const BEN = ["Ben", "Fjord Tools\nHarbour 3", "", "20"];

/** `[Name]` is a merge field, `[=…]` a field with that instruction. */
class Letter {
  readonly fields: Record<string, FieldDef> = {};
  private n = 0;
  private f = 0;
  runs(text: string): Run[] {
    return text.split(/(\[[^\]]*\])/).filter(Boolean).map((t) => {
      const m = /^\[(=?)(.*)\]$/.exec(t);
      if (!m) return { text: t, style: { ...DEFAULT_CHAR_STYLE } };
      const instruction = m[1] ? m[2]! : buildInstruction({ type: "MERGEFIELD", name: m[2]! });
      const parsed = parseFieldInstruction(instruction);
      const spec = parseFieldSpec(parsed, DEFAULT_CHAR_STYLE);
      const id = `f${++this.f}`;
      this.fields[id] = { id, instruction, name: parsed.name, kind: "builtin", ...(spec ? { spec } : {}) };
      return { text: `«${id}»`, style: { ...DEFAULT_CHAR_STYLE, bold: true, fieldId: id } };
    });
  }
  p(text: string, style: Partial<Paragraph["style"]> = {}): Paragraph {
    return { kind: "paragraph", id: `p${++this.n}`, revision: 0, runs: text ? this.runs(text) : [{ text: "", style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...style } };
  }
  table(...cells: Paragraph[][]): TableBlock {
    return { kind: "table", id: `t${++this.n}`, revision: 0, colFractions: cells.map(() => 1 / cells.length), rows: [{ cells: cells.map((blocks) => ({ id: `c${++this.n}`, blocks })) }] } as TableBlock;
  }
  doc(blocks: Block[], extra: Partial<Document> = {}): Document {
    return { section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } }, blocks, fields: this.fields, ...extra };
  }
}
const texts = (blocks: readonly Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : []));
const fill = (doc: Document, row: string[], n?: number) => fillDocument(doc, FIELDS, row, n);

describe("filling in a letter", () => {
  it("puts in the values with the look of the field, and leaves the document alone", () => {
    const l = new Letter();
    const doc = l.doc([l.p("Dear [First_Name], welcome."), l.p("Bye.")]);
    const before = structuredClone(doc);
    const out = fill(doc, ADA);
    expect(texts(out.blocks)).toEqual(["Dear Ada, welcome.", "Bye."]);
    expect((out.blocks[0] as Paragraph).runs[1]!.style).toEqual({ ...DEFAULT_CHAR_STYLE, bold: true });
    expect(out.fields).toBeUndefined();
    expect(out.blocks[1]).toBe(doc.blocks[1]);
    expect(out.blocks[0]!.revision).not.toBe(fill(doc, BEN, 1).blocks[0]!.revision);
    expect(doc).toEqual(before);
  });

  it("leaves no empty line where a line held nothing but empty fields", () => {
    const l = new Letter();
    const doc = l.doc([l.p("[First Name]\v[Title] [Company]\vOslo"), l.p("[Company]"), l.p(""), l.p("At [Company]"), l.p("Oslo\v[Company]")]);
    expect(texts(fill(doc, ["Ada", "", "", ""]).blocks)).toEqual(["Ada\vOslo", "", "At ", "Oslo"]);
    expect(texts(fill(doc, BEN).blocks)).toEqual(["Ben\v Fjord Tools\vHarbour 3\vOslo", "Fjord Tools\vHarbour 3", "", "At Fjord Tools\vHarbour 3", "Oslo\vFjord Tools\vHarbour 3"]);
  });

  it("keeps a paragraph where one is needed", () => {
    const l = new Letter();
    const doc = l.doc([l.table([l.p("[Company]")], [l.p("x"), l.p("[Company]")]), l.p("[Company]", { pageBreakBefore: true })]);
    expect(texts(fill(doc, ADA).blocks)).toEqual(["", "x", ""]);
    expect(fill(doc, ADA).blocks[0]!.revision).toBeGreaterThan(0);
    expect(texts(fill(l.doc([l.p("[Company]")]), ADA).blocks)).toEqual([""]);
  });

  it("fills in headers, notes and text boxes", () => {
    const l = new Letter();
    const box = { kind: "shape", id: "s", revision: 0, geometry: { preset: "rect" }, widthPx: 90, heightPx: 90, align: "left", text: { blocks: [l.p("[First Name]")] } } as Block;
    const doc = l.doc([l.p("x"), box], { footnotes: { n: [l.p("Note for [First Name]")] } });
    doc.section.header = [l.p("To [First Name]")];
    doc.section.footer = [l.p("Fjord Tools")];
    const out = fill(doc, ADA);
    expect([texts(out.section.header!), texts(out.footnotes!.n!), texts((out.blocks[1] as { text: { blocks: Block[] } }).text.blocks)]).toEqual([["To Ada"], ["Note for Ada"], ["Ada"]]);
    expect(out.section.footer).toBe(doc.section.footer);
  });

  it("settles conditions, with fields in them", () => {
    const l = new Letter();
    const dear = '[= IF { MERGEFIELD Title } = "" "Hello { MERGEFIELD First_Name }" "Dear { MERGEFIELD "Title" }" ]';
    const doc = l.doc([l.p(`${dear},`), l.p('[= IF { MERGEFIELD Amount } > 100 "Large" "" ]'), l.p('[= IF 1 = 1 "static" "" ]')]);
    expect(texts(fill(doc, ADA).blocks)).toEqual(["Dear Ms,", "Large", "«f3»"]);
    expect(texts(fill(doc, BEN).blocks)).toEqual(["Hello Ben,", "«f3»"]);
    expect(Object.keys(fill(doc, ADA).fields!)).toEqual(["f3"]);
  });

  it("leaves a field for which there is no column, and says what is needed", () => {
    const l = new Letter();
    const doc = l.doc([l.p("[First Name] [Town] [first_name]"), l.p('[= IF { MERGEFIELD Town } = "" "" "x" ][= GREETINGLINE \\l 1033 ]')]);
    expect(texts(fill(doc, ADA).blocks)[0]).toBe("Ada «f2» Ada");
    expect(mergeFieldsOf(doc)).toEqual({ names: ["First_Name", "Town"], composed: true });
    expect(mergeFieldsOf({ ...doc, blocks: [l.p("x")] })).toEqual({ names: [], composed: false });
    expect(isMergeField(doc.fields!.f1)).toBe(true);
    expect(isMergeField({ id: "x", instruction: " PAGE ", name: "PAGE", kind: "builtin", spec: { type: "PAGE" } })).toBe(false);
  });

  it("moves bookmarks along", () => {
    const l = new Letter();
    const [a, b] = [l.p("Dear [First Name], hello"), l.p("[Company]")];
    const len = textOfRuns(a.runs).length;
    const doc = l.doc([a, b], { bookmarks: { end: { start: { blockId: a.id, offset: len - 5 }, end: { blockId: a.id, offset: len } }, gone: { start: { blockId: b.id, offset: 0 }, end: { blockId: b.id, offset: 0 } } } });
    expect(fill(doc, ADA).bookmarks).toEqual({ end: { start: { blockId: a.id, offset: 10 }, end: { blockId: a.id, offset: 15 } } });
  });

  it.each([
    [" MERGEFIELD X \\* Upper ", "ada berg", "ADA BERG"],
    [" MERGEFIELD X \\* Caps \\b \"at \" \\f \"!\"", "ada berg", "at Ada Berg!"],
    [" MERGEFIELD X \\b \"at \" ", "", ""],
    [' MERGEFIELD X \\# "$ #,##0.00" ', "1234.5", "$ 1,234.50"],
    [' MERGEFIELD X \\# "$ #,##0.00" ', "n/a", "n/a"],
    [' MERGEFIELD X \\@ "d MMMM yyyy" ', "2027-03-01", "1 March 2027"],
    [' MERGEFIELD X \\@ "d MMMM yyyy" ', "1/3/27", "1/3/27"],
  ])("formats by %s", (instruction, value, out) => {
    expect(formatMergeValue(parseFieldInstruction(instruction), value)).toBe(out);
  });
});

it("shows a field by its name and writes it as Word does", () => {
  const spec = { type: "MERGEFIELD", name: "First Name" } as const;
  expect(buildInstruction(spec)).toBe(" MERGEFIELD First_Name \\* MERGEFORMAT ");
  expect(evaluateField(parseFieldSpec(parseFieldInstruction(buildInstruction(spec)), DEFAULT_CHAR_STYLE)!, DEFAULT_CHAR_STYLE, { now: new Date(0) })).toEqual({ kind: "runs", runs: [{ text: "«First Name»", style: DEFAULT_CHAR_STYLE }] });
  const when = { type: "IF", operandA: "{ MERGEFIELD Title }", op: "=", operandB: "", trueRuns: [{ text: "Hi { MERGEFIELD Name }", style: DEFAULT_CHAR_STYLE }], falseRuns: [] } as const;
  const instruction = buildInstruction({ ...when, trueRuns: [...when.trueRuns], falseRuns: [] });
  expect(instruction).toBe(' IF { MERGEFIELD Title } = "" "Hi { MERGEFIELD Name }" "" ');
  expect(parseFieldSpec(parseFieldInstruction(instruction), DEFAULT_CHAR_STYLE)).toMatchObject({ operandA: "{ MERGEFIELD Title }", operandB: "", trueRuns: [{ text: "Hi { MERGEFIELD Name }" }] });
});

describe("all letters in one document", () => {
  it("starts each on a new page, with page numbers and headers of its own", () => {
    const l = new Letter();
    const doc = l.doc([l.p("Dear [First Name]"), l.table([l.p("[Title]")])], { bookmarks: { here: { start: { blockId: "p1", offset: 0 }, end: { blockId: "p1", offset: 0 } } } });
    doc.section.header = [l.p("To [First Name]")];
    doc.section.footer = [l.p("Fjord Tools")];
    const all = combineLetters([ADA, BEN, ADA].map((row, n) => fill(doc, row, n)))!;
    const sections = resolveSections(all);
    expect(sections.map((s) => [s.breakType, s.props.pageNumberStart, texts(s.props.header!)])).toEqual([["nextPage", 1, ["To Ada"]], ["nextPage", 1, ["To Ben"]], ["nextPage", 1, ["To Ada"]]]);
    expect(texts(all.blocks)).toEqual(["Dear Ada", "Ms", "", "Dear Ben", "", "", "Dear Ada", "Ms"]);
    expect(all.section.footer).toBe(doc.section.footer);
    expect(all.blocks.some((b) => b.kind === "paragraph" && b.style.sectionBreak?.props.footer)).toBe(false);
    const ids = all.blocks.map((b) => b.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(Object.keys(all.bookmarks!)).toEqual(["here", "here__2", "here__3"]);
  });

  it("keeps the sections of a letter that has more than one", () => {
    const l = new Letter();
    const doc = l.doc([l.p("[First Name]", { sectionBreak: { type: "nextPage", props: { pageWidthPx: 500 } } }), l.p("End")]);
    doc.section.footer = [l.p("For [First Name]")];
    const sections = resolveSections(combineLetters([ADA, BEN].map((row, n) => fill(doc, row, n)))!);
    expect(sections.map((s) => [s.props.pageWidthPx, s.props.pageNumberStart, texts(s.props.footer!)[0]])).toEqual([[500, 1, "For Ada"], [800, undefined, "For Ada"], [500, 1, "For Ben"], [800, undefined, "For Ben"]]);
  });

  it("numbers the lists of each letter from the start", () => {
    const l = new Letter();
    const level = { format: "decimal", text: "%1.", start: 1, indentLeftPx: 48, hangingPx: 24 } as const;
    const doc = l.doc([l.p("[First Name]", { list: { listId: "a", level: 0 } })], { lists: { a: { id: "a", levels: [level] } } });
    const all = combineLetters([ADA, BEN].map((row, n) => fill(doc, row, n)))!;
    expect(new Set(all.blocks.map((b) => (b as Paragraph).style.list!.listId)).size).toBe(2);
  });

  it("numbers the captions of each letter from the start, and refers to its own", () => {
    const l = new Letter();
    const caption = l.p("Figure [=SEQ Figure]: Sales of [Company]");
    const inBox = { kind: "shape", id: "box", revision: 0, text: { blocks: [l.p("Figure [=SEQ Figure]")] } } as unknown as Block;
    const doc = l.doc([l.p("See [=REF _Ref1 \\h] and [=REF plan \\h]."), caption, inBox, l.p("Table [=SEQ Table], for [First Name]"), l.p("Figure [=SEQ Figure]")], {
      bookmarks: { _Ref1: { start: { blockId: caption.id, offset: 0 }, end: { blockId: caption.id, offset: 0 }, whole: true }, plan: { start: { blockId: caption.id, offset: 7 }, end: { blockId: caption.id, offset: 11 } } },
    });
    const reads = (d: Document): string[] => resolveReferences(d).doc.blocks.flatMap((b) => texts(b.kind === "shape" ? b.text!.blocks : [b]));
    const one = ([name, company]: readonly [string, string]): string[] => [`See Figure 1: Sales of ${company} and 1.`, `Figure 1: Sales of ${company}`, "Figure 2", `Table 1, for ${name}`, "Figure 3"];
    const rows = [["Ada", "Tools"], ["Ben", "Harbour"], ["Cleo", "Mills"]] as const;
    const letters = rows.map(([name, company], n) => fill(doc, [name, company, "", ""], n));
    expect(letters.map(reads)).toEqual(rows.map(one));
    const all = combineLetters(letters)!;
    expect(reads(all)).toEqual(rows.flatMap(one));
    // The first of each kind says so, and only in the letters after the first.
    expect(Object.values(all.fields!).filter((f) => /\\r 1/.test(f.instruction)).map((f) => f.name)).toEqual(["SEQ", "SEQ", "SEQ", "SEQ"]);
  });

  it("makes five hundred letters quickly", () => {
    const l = new Letter();
    const doc = l.doc([l.p("Dear [First Name]"), ...Array.from({ length: 60 }, (_, i) => l.p(`Paragraph ${i} of a letter that goes on for two pages.`))]);
    const start = performance.now();
    const all = combineLetters((function* () { for (let n = 0; n < 500; n++) yield fill(doc, ADA, n); })())!;
    expect(all.blocks).toHaveLength(500 * 61);
    expect(performance.now() - start).toBeLessThan(5000);
  });
});
