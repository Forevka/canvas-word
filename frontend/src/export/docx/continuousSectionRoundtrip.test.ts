// Continuous sections from Word files and back: which breaks are kept, what the sections
// say about their headers, and that a saved file opens as the same document.
import "../../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Document, Paragraph } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import { writeDocx } from "./writeDocx";

const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const CONT = '<w:type w:val="continuous"/>';
const TWO = '<w:cols w:num="2" w:space="720"/>';
const p = (text: string, pPr = ""): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${text ? `<w:r><w:t>${text}</w:t></w:r>` : ""}</w:p>`;
const sect = (inner: string): string => `<w:sectPr>${inner}</w:sectPr>`;
const file = (body: string, last: string, headers: string[] = []): Uint8Array =>
  makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(`${body}${sect(last)}`),
    "word/_rels/document.xml.rels": relsXml(headers.map((h) => ({ id: `r${h}`, type: REL_TYPES.header, target: `${h}.xml` }))),
    "word/styles.xml": '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>',
    ...Object.fromEntries(headers.map((h) => [`word/${h}.xml`, headerPartXml(p(h))])),
  });
const ref = (name: string, type = "default"): string => `<w:headerReference w:type="${type}" r:id="r${name}"/>`;

const textOf = (b: unknown): string => (b as Paragraph).runs.map((r) => r.text).join("");
/** Paragraph texts with the sections they end: "Title|nextPage,1|". */
const show = (d: Document): string =>
  [
    ...d.blocks.map((b) => {
      const s = (b as Paragraph).style.sectionBreak;
      const columns = s ? (s.props.columns === undefined ? d.section.columns : s.props.columns) : null;
      return textOf(b) + (s ? `|${s.type},${columns?.count ?? 1}|` : "");
    }),
    `(${d.section.breakType ?? "nextPage"},${d.section.columns?.count ?? 1})`,
  ].join(" ");
const again = (d: Document): Document => runImport(writeDocx(d, {}).bytes).doc;
const partsOf = (d: Document): Record<string, string> => Object.fromEntries(Object.entries(unzipSync(writeDocx(d, {}).bytes)).map(([k, v]) => [k, strFromU8(v)]));

describe("continuous sections from Word", () => {
  const paper = file(p("Title") + p("Abstract", sect(PAGE)) + p("One") + p("Two", sect(CONT + PAGE + TWO)) + p("End"), CONT + PAGE);

  it("keep a title across the page above two columns", () => {
    const { doc } = runImport(paper);
    expect(show(doc)).toBe("Title Abstract|nextPage,1| One Two|continuous,2| End (continuous,1)");
    const tree = createLayoutEngine().layout(doc);
    expect(tree.pages).toHaveLength(1);
    expect(tree.pages[0]!.regions!.map((r) => r.columns.length)).toEqual([1, 2, 1]);
    expect(show(again(doc))).toBe(show(doc));
  });

  it("keep columns that the document ends in, and one column before them", () => {
    const { doc } = runImport(file(p("Title", sect(PAGE)) + p("One") + p("Two"), CONT + PAGE + TWO));
    expect(show(doc)).toBe("Title|nextPage,1| One Two (continuous,2)");
    expect((doc.blocks[0] as Paragraph).style.sectionBreak!.props.columns).toBeNull();
    expect(show(again(doc))).toBe(show(doc));
  });

  it("start a new page where the next section does", () => {
    const { doc } = runImport(file(p("a", sect(PAGE)) + p("b", sect(CONT + PAGE + TWO)) + p("c"), PAGE));
    expect(show(doc)).toBe("a|nextPage,1| b|continuous,2| c (nextPage,1)");
  });

  it("are left out where nothing changes", () => {
    const { doc } = runImport(file(p("a", sect(PAGE)) + p("b", sect(CONT + PAGE)) + p("c", sect(CONT + PAGE)) + p("d"), CONT + PAGE));
    expect(doc.blocks.some((b) => (b as Paragraph).style.sectionBreak)).toBe(false);
    const two = runImport(file(p("a", sect(PAGE + TWO)) + p("b", sect(CONT + PAGE + TWO)) + p("c"), CONT + PAGE)).doc;
    expect(show(two)).toBe("a|nextPage,2| b|continuous,2| c (continuous,1)");
  });

  it("are kept where the side margins change", () => {
    const narrow = PAGE.replace('w:left="1440"', 'w:left="2880"');
    const { doc } = runImport(file(p("a", sect(PAGE)) + p("b", sect(CONT + narrow)) + p("c"), CONT + PAGE));
    expect(show(doc)).toBe("a|nextPage,1| b|continuous,1| c (continuous,1)");
    expect((doc.blocks[1] as Paragraph).style.sectionBreak!.props.marginPx!.left).toBe(192);
    expect((again(doc).blocks[1] as Paragraph).style.sectionBreak!.props.marginPx!.left).toBe(192);
  });

  it("don't leave a gap for an empty paragraph that only holds the break", () => {
    const { doc } = runImport(file(p("Title") + p("", sect(PAGE)) + p("One") + p("", sect(CONT + PAGE + TWO)) + p("End"), CONT + PAGE));
    expect(show(doc)).toBe("Title|nextPage,1| One|continuous,2| End (continuous,1)");
  });
});

describe("column breaks", () => {
  it("come back where they were, in a text and in an empty paragraph", () => {
    const { doc } = runImport(file(p("Title", sect(PAGE)) + p("Left") + `<w:p><w:r><w:br w:type="column"/><w:t>Right</w:t></w:r></w:p>` + p("More", sect(CONT + PAGE + TWO)) + p("End"), CONT + PAGE));
    const breaks = (d: Document): boolean[] => d.blocks.map((b) => !!(b as Paragraph).style.columnBreakBefore);
    expect(breaks(doc)).toEqual([false, false, true, false, false]);
    const back = again(doc);
    expect(breaks(back)).toEqual(breaks(doc));
    expect(show(back)).toBe(show(doc));
    (doc.blocks[2] as Paragraph).runs = [{ ...(doc.blocks[2] as Paragraph).runs[0]!, text: "" }];
    expect(breaks(again(doc))).toEqual(breaks(doc));
  });
});

describe("headers of several sections", () => {
  it("come from the section before when one leaves them out", () => {
    const { doc } = runImport(file(p("Title", sect(ref("h1") + PAGE)) + p("One"), CONT + PAGE + TWO, ["h1"]));
    expect(textOf(doc.section.header![0])).toBe("h1");
    expect((doc.blocks[0] as Paragraph).style.sectionBreak!.props.header).toBeUndefined();
  });

  it("stay with the section that starts the page", () => {
    const { doc } = runImport(file(p("Title", sect(ref("h1") + ref("f1", "first") + PAGE + "<w:titlePg/>")) + p("One"), ref("h2") + CONT + PAGE + TWO, ["h1", "f1", "h2"]));
    const own = (d: Document): (string | undefined)[] => {
      const s = (d.blocks[0] as Paragraph).style.sectionBreak!.props;
      return [s.header, s.headerFirst, d.section.header, d.section.headerFirst].map((b) => b && textOf(b[0]));
    };
    expect(own(doc)).toEqual(["h1", "f1", "h2", undefined]);
    expect(createLayoutEngine().layout(doc).pages[0]!.headerSource).toBe("headerFirst");
    expect(own(again(doc))).toEqual(["h1", "f1", "h2", undefined]);
  });

  it("are written once, the later sections being linked to the one before", () => {
    const doc = DocumentBuilder.create().header((s) => void s.paragraph("Report")).paragraph("a").sectionBreak().paragraph("b").sectionBreak({ columns: { count: 2 }, breakType: "continuous" }).paragraph("c").build();
    const parts = partsOf(doc);
    const refs = [...parts["word/document.xml"]!.matchAll(/<w:headerReference [^>]*r:id="([^"]*)"/g)].map((m) => m[1]);
    expect(refs).toHaveLength(1);
    expect(refs[0]).not.toBe("");
    expect(Object.keys(parts).filter((k) => /header\d+\.xml$/.test(k))).toHaveLength(1);
      const back = again(doc);
    expect(back.blocks.some((x) => (x as Paragraph).style.sectionBreak?.props.header)).toBe(false);
    expect(back.section.header!.map(textOf)).toEqual(["Report"]);
  });

  it("keep a first page's footer from bringing back the first header of a section before", () => {
    const doc = DocumentBuilder.create()
      .header((s) => void s.paragraph("Usual"))
      .footer((s) => void s.paragraph("Last"), { variant: "first" })
      .paragraph("a")
      .sectionBreak({ headerFirst: (s) => void s.paragraph("Cover"), orientation: "landscape" })
      .paragraph("b")
      .build();
    const back = again(doc);
    expect((back.section.headerFirst ?? back.section.header)!.map(textOf)).toEqual(["Usual"]);
  });

  /** Every relationship a document names is there, with its part and that part's type. */
  const checkParts = (parts: Record<string, string>): void => {
    const xml = parts["word/document.xml"]!;
    expect(xml).not.toContain('r:id=""');
    const targets = new Map([...parts["word/_rels/document.xml.rels"]!.matchAll(/<Relationship [^>]*>/g)].map(([r]) => [/ Id="([^"]*)"/.exec(r)![1]!, / Target="([^"]*)"/.exec(r)![1]!]));
    const refs = [...xml.matchAll(/<w:(header|footer)Reference [^>]*r:id="([^"]*)"/g)];
    expect(refs.length).toBeGreaterThan(0);
    for (const [, kind, id] of refs) {
      const target = targets.get(id!)!;
      expect(parts[`word/${target}`]).toContain(kind === "header" ? "<w:hdr" : "<w:ftr");
      expect(parts["[Content_Types].xml"]).toMatch(new RegExp(`PartName="/word/${target}" ContentType="[^"]*\\.${kind}\\+xml"`));
    }
  };
  /** What stands in the bottom margin of each page. */
  const footers = (d: Document): string[] =>
    createLayoutEngine().layout(d).pages.map((page) => (page.footer ?? []).flatMap((b) => b.lines.flatMap((l) => l.fragments.map((f) => f.text))).join("").replace(/\s/g, ""));

  it("are written when only the section before the break has one", () => {
    const d = DocumentBuilder.create().paragraph("First").sectionBreak({ footer: (s) => s.paragraph("OWN FOOTER") }).paragraph("Second").build();
    checkParts(partsOf(d));
    expect(footers(d)).toEqual(["OWNFOOTER", ""]);
  });

  it("stay apart in two sections, with roman numbers and then arabic ones from 1", () => {
    const d = DocumentBuilder.create()
      .header((s) => s.paragraph("Body header")).footer((s) => s.paragraph("Page ").pageField())
      .pageSetup({ pageNumberStart: 1 })
      .paragraph("Preface").pageBreak().paragraph("Contents")
      .sectionBreak({ header: (s) => s.paragraph("Front header"), footer: (s) => s.paragraph("Front ").pageField("roman"), pageNumberStart: 1 })
      .paragraph("One").pageBreak().paragraph("Two").build();
    const parts = partsOf(d);
    checkParts(parts);
    expect(parts["word/document.xml"]!.match(/<w:pgNumType w:start="1"\/>/g)).toHaveLength(2);
    expect(footers(d)).toEqual(["Fronti", "Frontii", "Page1", "Page2"]);
    const back = again(d);
    expect(footers(back)).toEqual(footers(d));
    const headers = (x: Document): string[] => createLayoutEngine().layout(x).pages.map((page) => page.header!.map((b) => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join("")).join("").replace(/\s/g, ""));
    expect(headers(back)).toEqual(["Frontheader", "Frontheader", "Bodyheader", "Bodyheader"]);
    expect(footers(again(back))).toEqual(footers(d));
  });

  it("take no room in a section before them that has none", () => {
    const { doc } = runImport(file(p("Cover", sect(PAGE)) + p("Text"), PAGE.replace('w:w="12240" w:h="15840"', 'w:w="15840" w:h="12240"').replace('w:top="1440"', 'w:top="720"') + ref("h1"), ["h1"]));
    expect((doc.blocks[0] as Paragraph).style.sectionBreak!.props.header).toEqual([]);
    expect(createLayoutEngine().layout(doc).pages[0]!.contentTopPx).toBe(96);
    const xml = partsOf(doc)["word/document.xml"]!;
    expect(xml.match(/headerReference/g)).toHaveLength(1);
    expect((again(doc).blocks[0] as Paragraph).style.sectionBreak!.props.header).toEqual([]);
  });

  describe("on chapters of a thesis", () => {
    const heading = (text: string): string => p(text, '<w:pStyle w:val="Heading1"/>');
    const wide = PAGE + "<w:titlePg/>";
    /** The header of every page, "-" where there is none. */
    const pages = (d: Document): string[] =>
      createLayoutEngine().layout(d).pages.map((page) => (page.header ?? []).flatMap((b) => ("lines" in b ? b.lines : [])).flatMap((l) => l.fragments.map((f) => ("text" in f ? f.text : ""))).join("") || "-");
    const next = (text: string): string => p(text, "<w:pageBreakBefore/>");

    it("stay different, with a title page that has none and a chapter linked to the one before", () => {
      const { doc, warnings } = runImport(
        file(
          p("A thesis", sect(PAGE)) +
            heading("One") + next("more") + p("", sect(ref("Introduction") + PAGE)) +
            heading("Two") + next("more") + p("", sect(PAGE)) +
            heading("Three") + next("more"),
          ref("Results") + PAGE,
          ["Introduction", "Results"],
        ),
      );
      const shown = ["-", "Introduction", "Introduction", "Introduction", "Introduction", "Results", "Results"];
      expect(pages(doc)).toEqual(shown);
      expect(warnings.map((w) => w.code)).not.toContain("section-bands-flattened");
      const back = again(doc);
      expect(pages(back)).toEqual(shown);
      expect(pages(again(back))).toEqual(shown);
      expect(Object.keys(partsOf(doc)).filter((k) => /header\d+\.xml$/.test(k))).toHaveLength(2);
    });

    it("don't leave a page empty where a chapter starts below an empty line", () => {
      const { doc } = runImport(file(p("Title", sect(PAGE)) + p("") + heading("One") + p("", sect(ref("a") + PAGE)) + p("") + heading("Two"), ref("b") + PAGE, ["a", "b"]));
      expect(pages(doc)).toEqual(["-", "a", "b"]);
    });

    it("begin anew where every chapter has a first page of its own kind", () => {
      const { doc } = runImport(file(p("one") + next("more") + p("", sect(ref("run") + ref("open", "first") + wide)) + p("two") + next("more"), wide, ["run", "open"]));
      expect(pages(doc)).toEqual(["open", "run", "open", "run"]);
      expect(pages(again(doc))).toEqual(["open", "run", "open", "run"]);
    });

    it("are not shown on a first page that is said to be different and has none", () => {
      const { doc } = runImport(file(p("Title") + next("more"), ref("run") + wide, ["run"]));
      expect(pages(doc)).toEqual(["-", "run"]);
      expect(pages(again(doc))).toEqual(["-", "run"]);
    });

    it("don't break the page when they only say the same in another part, with another number in it", () => {
      const numbered = (n: number): string => headerPartXml(`<w:p w:rsidR="00${n}"><w:r><w:t xml:space="preserve">Report </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>${n}</w:t></w:r></w:fldSimple></w:p>`);
      const doc = runImport(
        makeDocx({
          "[Content_Types].xml": CONTENT_TYPES_XML,
          "word/document.xml": documentXml(`${p("a") + p("b", sect(ref("1") + PAGE)) + p("c", sect(ref("2") + PAGE)) + p("d")}${sect(ref("3") + PAGE)}`),
          "word/_rels/document.xml.rels": relsXml([1, 2, 3].map((n) => ({ id: `r${n}`, type: REL_TYPES.header, target: `header${n}.xml` }))),
          ...Object.fromEntries([1, 2, 3].map((n) => [`word/header${n}.xml`, numbered(n)])),
        }),
      );
      expect(doc.doc.blocks.some((b) => (b as Paragraph).style.sectionBreak)).toBe(false);
      expect(doc.warnings.map((w) => w.code)).not.toContain("section-bands-flattened");
    });

    it("are those of the next section where it goes on below, with a warning", () => {
      const { doc, warnings } = runImport(file(p("a", sect(ref("a") + PAGE)) + p("b"), ref("b") + CONT + PAGE, ["a", "b"]));
      expect(doc.blocks.some((b) => (b as Paragraph).style.sectionBreak)).toBe(false);
      expect(warnings.map((w) => w.code)).toContain("section-bands-flattened");
    });
  });

  it("don't reach sections that have none", () => {
    const doc = DocumentBuilder.create().paragraph("a").sectionBreak({ header: (s) => void s.paragraph("Own"), orientation: "landscape" }).paragraph("b").build();
    const back = again(doc);
    expect(textOf((back.blocks[0] as Paragraph).style.sectionBreak!.props.header![0])).toBe("Own");
    expect((back.section.header ?? []).map(textOf).join("")).toBe("");
  });
});
