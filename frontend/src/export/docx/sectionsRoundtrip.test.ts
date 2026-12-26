// Every section of a Word file is there after opening it, and after saving and opening it
// again: for all pairs of sections, for triples, and for what our own commands make.
import "../../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync, zipSync } from "fflate";
import { applyOps, resolveSections, type Block, type Document, type Paragraph, type SectionBreakType, type SectionPatch, type SectionProps } from "@cw/shared";
import { applyPageSetup, insertSectionBreak, pageSetupAt, setBandVariantEnabled, setColumnsCmd } from "../../editor/commands";
import type { Command } from "../../editor/state";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import { writeDocx } from "./writeDocx";

const CHAR = { fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
let ids = 0;
const para = (text: string, style: Partial<Paragraph["style"]> = {}): Paragraph => ({
  kind: "paragraph", id: `q${ids++}`, revision: 0, runs: [{ text, style: CHAR }],
  style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...style },
});
const saved = (d: Document): Uint8Array => writeDocx(d, {}).bytes;
const again = (d: Document): Document => runImport(saved(d)).doc;
const textOf = (blocks: Block[] | undefined): string => (blocks ?? []).map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind)).join("/");

/** Everything a section is, how it starts, and which text is in it. */
const sectionsOf = (d: Document): string[] =>
  resolveSections(d).map(({ props, breakType, startBlock, endBlock }) => {
    const { pageBorders: borders, breakType: _, header, headerFirst, headerEven, footer, footerFirst, footerEven, ...rest } = props;
    const bands = [header, headerFirst ?? header, headerEven ?? header, footer, footerFirst ?? footer, footerEven ?? footer].map(textOf);
    return JSON.stringify([breakType, textOf(d.blocks.slice(startBlock, endBlock + 1)), bands, borders?.top ?? null, Object.entries(rest).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : 1))]);
  });
/** What a reader sees: the size, number, header and footer of each page, and where every paragraph is. */
const look = (d: Document): string[] => {
  const words = (blocks: { lines: { fragments: { text: string }[] }[] }[] | undefined): string => (blocks ?? []).flatMap((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.text))).join("");
  return createLayoutEngine().layout(d).pages.map((p) => `${p.widthPx}x${p.heightPx} ${p.label} [${words(p.header)}] [${words(p.footer)}] ${p.blocks.map((b) => `${words([b])}@${Math.round(b.x)},${Math.round(b.y)}`).join(" ")}`);
};

const SIZE = '<w:pgSz w:w="12240" w:h="15840"/>';
const margins = (top = 1440, left = 1440): string => `<w:pgMar w:top="${top}" w:right="1440" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/>`;
const PAGE = SIZE + margins();
const FULL: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 }, headerDistancePx: 48, footerDistancePx: 48 };

/** A kind of section: as Word writes it, and as the model has it. */
const KINDS: Record<string, [xml: string, props: Partial<SectionProps>]> = {
  plain: [PAGE, {}],
  "two columns": [`${PAGE}<w:cols w:num="2" w:space="720" w:sep="1"/>`, { columns: { count: 2, gapPx: 48, sep: true } }],
  landscape: ['<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' + margins(), { pageWidthPx: 1056, pageHeightPx: 816 }],
  "low top": [SIZE + margins(3000), { marginPx: { top: 200, right: 96, bottom: 96, left: 96 } }],
  "wide left": [SIZE + margins(1440, 2880), { marginPx: { top: 96, right: 96, bottom: 96, left: 192 } }],
  "from 5": [`${PAGE}<w:pgNumType w:start="5"/>`, { pageNumberStart: 5 }],
  roman: [`${PAGE}<w:pgNumType w:fmt="lowerRoman"/>`, { pageNumberFormat: "roman" }],
  "line numbers": [`${PAGE}<w:lnNumType w:countBy="5"/>`, { lineNumbering: { countBy: 5 } }],
  borders: [`${PAGE}<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="336699"/></w:pgBorders>`, { pageBorders: { offsetFrom: "page", top: { style: "single", widthPx: 2, color: "#336699", spacePx: 32 } } }],
  header: [`<w:headerReference w:type="default" r:id="rown"/>${PAGE}`, { header: [para("own")] }],
  "first page": [`<w:headerReference w:type="first" r:id="rfirst"/><w:footerReference w:type="first" r:id="rfoot"/>${PAGE}<w:titlePg/>`, { headerFirst: [para("first")] }],
};
const TYPES: SectionBreakType[] = ["nextPage", "continuous", "evenPage", "oddPage"];
const names = Object.keys(KINDS);
const pairs = names.flatMap((a) => names.flatMap((b) => TYPES.map((t) => ({ kinds: [a, b], types: [t] }))));
/** Of the triples, those that come back to the same kind, and every 61st of the rest. */
const triples = names
  .flatMap((a) => names.flatMap((b) => names.flatMap((c) => TYPES.flatMap((s) => TYPES.map((t) => ({ kinds: [a, b, c], types: [s, t] }))))))
  .filter(({ kinds: [a, , c], types: [s, t] }, i) => (a === "plain" && c === "plain" && (s === "nextPage" || t === "nextPage")) || i % 61 === 0);
type Case = (typeof pairs)[number];

const made = ({ kinds, types }: Case): Document => {
  const patch = (k: string): SectionPatch => {
    const props = structuredClone(KINDS[k]![1]) as SectionPatch;
    const usual: SectionPatch = { header: [para("run")], footer: [para("foot {page}")], ...props };
    // One without a first page of its own must say so if the last section has one.
    if (KINDS[kinds[kinds.length - 1]!]![1].headerFirst) usual.headerFirst ??= usual.header!;
    return { ...FULL, columns: null, pageBorders: { offsetFrom: "page" }, ...usual };
  };
  const { columns, pageBorders, ...last } = patch(kinds[kinds.length - 1]!);
  return {
    section: { ...(last as SectionProps), ...(columns ? { columns } : {}), ...(pageBorders?.top ? { pageBorders } : {}), breakType: types[types.length - 1]! },
    blocks: kinds.flatMap((k, i) => [para(`${i} begins`), para(`${i} ends`, i < kinds.length - 1 ? { sectionBreak: { type: i === 0 ? "nextPage" : types[i - 1]!, props: patch(k) } } : {})]),
  };
};
const fromWord = ({ kinds, types }: Case): Uint8Array => {
  const p = (text: string, pPr = ""): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  // Headers would be those of the section before where a section leaves them out.
  const linked = (k: string): string => (KINDS[k]![0].includes('"default"') ? "" : '<w:headerReference w:type="default" r:id="rrun"/>') + '<w:footerReference w:type="default" r:id="rfoot"/>';
  const sect = (k: string, i: number): string => `<w:sectPr>${linked(k)}${i > 0 ? `<w:type w:val="${types[i - 1]}"/>` : ""}${KINDS[k]![0]}</w:sectPr>`;
  const part = { own: p("own"), first: p("first"), run: p("run"), foot: `<w:p><w:r><w:t xml:space="preserve">foot </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>` };
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(kinds.map((k, i) => (i < kinds.length - 1 ? p(`${i} begins`) + p(`${i} ends`, sect(k, i)) : p(`${i} begins`) + p(`${i} ends`) + sect(k, i))).join("")),
    "word/_rels/document.xml.rels": relsXml(Object.keys(part).map((n) => ({ id: `r${n}`, type: n === "foot" ? REL_TYPES.header.replace("header", "footer") : REL_TYPES.header, target: `${n}.xml` }))),
    ...Object.fromEntries(Object.entries(part).map(([n, xml]) => [`word/${n}.xml`, n === "foot" ? headerPartXml(xml).replaceAll("w:hdr", "w:ftr") : headerPartXml(xml)])),
  });
};
const nameOf = ({ kinds, types }: Case): string => kinds.map((k, i) => (i > 0 ? `|${types[i - 1]}| ` : "") + k).join(" ");
/** The cases for which `differs` says something. */
const wrong = (cases: Case[], differs: (c: Case) => boolean): string[] => cases.filter(differs).map(nameOf);
const same = (a: Document, b: Document): boolean => sectionsOf(a).join("\n") === sectionsOf(b).join("\n") && look(a).join("\n") === look(b).join("\n");

describe("two or three sections of any kind", () => {
  it("from Word are all there, each with everything it says", () => {
    const differs = (c: Case): boolean => sectionsOf(runImport(fromWord(c)).doc).join("\n") !== sectionsOf(made(c)).join("\n");
    expect(wrong(pairs, differs)).toEqual([]);
    expect(wrong(triples, differs)).toEqual([]);
  }, 60_000);

  it("from Word are the same after saving", () => {
    const differs = (c: Case): boolean => { const { doc } = runImport(fromWord(c)); return !same(doc, again(doc)); };
    expect(wrong(pairs, differs)).toEqual([]);
    expect(wrong(triples, differs)).toEqual([]);
  }, 60_000);

  it("made here are the same after saving", () => {
    const differs = (c: Case): boolean => { const d = made(c); return !same(d, again(d)); };
    expect(wrong(pairs, differs)).toEqual([]);
    expect(wrong(triples, differs)).toEqual([]);
  }, 60_000);
});

describe("sections made with our commands", () => {
  const at = (d: Document, from: number, to = from) => ({ anchor: { blockId: d.blocks[from]!.id, offset: 0 }, focus: { blockId: d.blocks[to]!.id, offset: textOf([d.blocks[to]!]).length } });
  const does = (d: Document, command: Command, from: number, to?: number): Document => {
    const t = command({ doc: d, selection: at(d, from, to) });
    return t ? applyOps(d, t.ops) : d;
  };
  const text = (): Document => ({ section: { ...FULL, header: [para("run")], footer: [para("foot {page}")] }, blocks: ["one", "two", "", "", "five", "six"].map((t) => para(t)) });

  it("come back after any few of them", () => {
    let seed = 7;
    const pick = <T,>(of: readonly T[]): T => of[(seed = (seed * 48271) % 2147483647) % of.length]!;
    const bad: string[] = [];
    for (let run = 0; run < 250; run++) {
      let d = text();
      const done: string[] = [];
      for (let i = 0; i < 5; i++) {
        const from = pick(d.blocks.map((_, k) => k));
        const [name, command] = pick<[string, Command]>([
          ...TYPES.map((t): [string, Command] => [`break ${t}`, insertSectionBreak(t)]),
          ...(["one", "two", "left"] as const).flatMap((c) => (["selection", "section", "fromHere"] as const).map((s): [string, Command] => [`columns ${c} ${s}`, setColumnsCmd(c, s)])),
          ["landscape", (s) => applyPageSetup({ ...pageSetupAt(s), pageWidthPx: 1056, pageHeightPx: 816 })(s)],
          ["margins from here", (s) => applyPageSetup({ ...pageSetupAt(s), marginPx: { top: 192, right: 192, bottom: 96, left: 192 } }, "fromHere")(s)],
          ["roman from 3", (s) => applyPageSetup({ ...pageSetupAt(s), pageNumberFormat: "roman", pageNumberStart: 3 })(s)],
          ["first page", setBandVariantEnabled("first", true)],
          ["even pages", setBandVariantEnabled("even", true)],
        ]);
        done.push(`${name} at ${from}`);
        d = does(d, command, from, Math.min(d.blocks.length - 1, from + pick([0, 0, 1])));
      }
      if (!same(d, again(d))) bad.push(done.join(", "));
    }
    expect(bad).toEqual([]);
  }, 60_000);

  it("start each chapter on its page, and columns in the middle of one stay there", () => {
    let d = text();
    for (const i of [1, 3]) d = does(d, insertSectionBreak("nextPage"), i);
    expect(look(d).length).toBeGreaterThan(2);
    expect(look(again(d))).toEqual(look(d));
    let e = does(text(), setColumnsCmd("two", "selection"), 2, 3);
    e = does(e, setColumnsCmd("one", "selection"), 2, 3);
    expect(look(e)).toHaveLength(1);
    expect(look(again(e))).toEqual(look(e));
  });
});

describe("a header for the first page or for even pages only", () => {
  it("leaves the ordinary footer on them, in the file too", () => {
    for (const slot of ["headerFirst", "headerEven"] as const) {
      const d: Document = { section: { ...FULL, header: [para("run")], [slot]: [para("other")], footer: [para("foot")] }, blocks: [para("one"), para("two", { pageBreakBefore: true })] };
      const xml = strFromU8(unzipSync(saved(d))["word/document.xml"]!);
      expect(xml).toContain(`<w:footerReference w:type="${slot === "headerFirst" ? "first" : "even"}"`);
      expect(look(again(d))).toEqual(look(d));
      // The same where only the section before has one.
      const { [slot]: own, ...rest } = d.section;
      const two: Document = { section: rest, blocks: [...d.blocks.slice(0, 1), para("two", { pageBreakBefore: true, sectionBreak: { type: "nextPage", props: { [slot]: own! } } }), para("three"), para("four", { pageBreakBefore: true })] };
      expect(look(again(two))).toEqual(look(two));
    }
  });
});

/** What each page starts with. */
const starts = (d: Document): string[] =>
  createLayoutEngine().layout(d).pages.map((p) => p.blocks.flatMap((b) => ("lines" in b ? b.lines : [])).map((l) => l.fragments.map((f) => f.text).join("")).find((l) => l.trim() !== "") ?? "");

describe("many sections in a row that are all alike", () => {
  const p = (t: string, pPr = ""): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${t ? `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>` : ""}</w:p>`;
  const file = (body: string): Uint8Array =>
    makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(`${body}<w:sectPr>${PAGE}</w:sectPr>`),
      "word/styles.xml": '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>',
    });
  const all = Array.from({ length: 40 }, (_, i) => i + 1);

  it("each start a page: the letters of a mail merge from another program", () => {
    const { doc } = runImport(file(all.map((n) => p(`Dear reader ${n},`) + p("Thank you.") + (n < 40 ? p("Regards", `<w:sectPr>${PAGE}</w:sectPr>`) : p("Regards"))).join("")));
    const each = all.map((n) => `Dear reader ${n},`);
    expect(starts(doc)).toEqual(each);
    expect(starts(again(doc))).toEqual(each);
  });

  it("each start a page: the subsections of a generated report, with a heading or without", () => {
    const title = (n: number): string => (n % 5 === 1 ? p(`Chapter ${n}`, '<w:pStyle w:val="Heading1"/>') : p(`Part ${n}`));
    const { doc } = runImport(file(all.map((n) => title(n) + p("Text.") + (n < 40 ? p("", `<w:sectPr>${PAGE}</w:sectPr>`) : "")).join("")));
    const each = all.map((n) => (n % 5 === 1 ? `Chapter ${n}` : `Part ${n}`));
    expect(starts(doc)).toEqual(each);
    expect(doc.blocks.some((b) => (b as Paragraph).style.pageBreakBefore)).toBe(false);
    expect(starts(again(doc))).toEqual(each);
  });
});

describe("an empty paragraph in front of a section that goes on below", () => {
  const BELOW = `<w:sectPr><w:type w:val="continuous"/>${PAGE}</w:sectPr>`;
  it("has a line of its own if it was made here, in the file too", () => {
    const d: Document = {
      section: { ...FULL, breakType: "continuous" },
      blocks: [para("one"), para("", { sectionBreak: { type: "nextPage", props: {} } }), para("two"), para(""), para("", { sectionBreak: { type: "continuous", props: {} } }), para("three")],
    };
    const back = again(d);
    expect(sectionsOf(back)).toEqual(sectionsOf(d));
    expect(look(back)).toEqual(look(d));
    expect(back.blocks).toHaveLength(d.blocks.length);
    expect(strFromU8(unzipSync(saved(again(back)))["word/document.xml"]!)).toBe(strFromU8(unzipSync(saved(back))["word/document.xml"]!));
  });

  it("takes no room if it only holds the break in a Word file, where it takes none either", () => {
    const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const { doc } = runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(`${p("one")}<w:p><w:pPr>${BELOW}</w:pPr></w:p>${p("two")}${BELOW}`) }));
    expect(doc.blocks).toHaveLength(2);
    expect(again(doc).blocks).toHaveLength(2);
  });
});

it("a section that starts in the next column is still one in the file", () => {
  const xml = (d: Document): string => strFromU8(unzipSync(saved(d))["word/document.xml"]!);
  const bytes = fromWord({ kinds: ["two columns", "two columns"], types: ["nextPage"] });
  const files = unzipSync(bytes);
  files["word/document.xml"] = new TextEncoder().encode(strFromU8(files["word/document.xml"]!).replace('"nextPage"', '"nextColumn"'));
  const { doc } = runImport(zipSync(files));
  expect(xml(doc).match(/<w:type [^>]*>/g)).toEqual(['<w:type w:val="nextPage"/>', '<w:type w:val="nextColumn"/>']);
  doc.section.breakType = "continuous";
  expect(xml(doc).match(/<w:type [^>]*>/g)).toEqual(['<w:type w:val="nextPage"/>', '<w:type w:val="continuous"/>']);
});
