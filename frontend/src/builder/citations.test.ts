import { describe, expect, it } from "vitest";
import { displayDocument, listMarkers, textOfRuns, type Block } from "@cw/shared";
import { writeDocx } from "../export/docx/writeDocx";
import { runImport } from "../import/docx/pipeline";
import { DocumentBuilder } from "./index";

const texts = (blocks: Block[]): string[] => blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : `[${b.kind}]`));

const BIB = `
@article{marsh2021, author = {Marsh, Elena and Oduya, Tobias}, title = {How long documents get written},
  journal = {Journal of Invented Studies}, year = 2021, volume = 14, number = 2, pages = {101--118}}
@book{halloran2018, author = {Halloran, Ruth}, title = {The patient page}, publisher = {Harbour Press}, year = 2018}
@book{never, author = {Never, Nora}, title = {Not cited}, publisher = {Harbour Press}, year = 2000}
`;

describe("sources and citations", () => {
  it("cites sources read from BibTeX, and lists the cited ones under a heading", () => {
    const b = DocumentBuilder.create();
    const doc = b
      .sources(BIB)
      .paragraph("Known ").citation(["halloran2018", { tag: "marsh2021", locator: "104" }]).text(".")
      .end().bibliography()
      .build();
    expect(b.warnings).toEqual([]);
    expect(texts(doc.blocks).slice(0, 3)).toEqual(["Known (Halloran, 2018; Marsh & Oduya, 2021, p. 104).", "References", "[custom]"]);
    const shown = texts(displayDocument(doc)!.doc.blocks);
    expect(shown.filter((t) => t.startsWith("Halloran") || t.startsWith("Marsh"))).toHaveLength(2);
    expect(shown.join("\n")).not.toContain("Never");
  });

  it("numbers by the whole document, whatever comes after the list", () => {
    const doc = DocumentBuilder.create()
      .sources(BIB)
      .citationStyle("ieee")
      .bibliography({ all: true, heading: "Literature" })
      .paragraph("A ").citation("marsh2021").text(" b ").citation("halloran2018").text(" c ").citation("marsh2021")
      .build();
    expect(texts(doc.blocks)[0]).toBe("Literature");
    expect(texts(doc.blocks)).toContain("A [1] b [2] c [1]");
    expect(texts(displayDocument(doc)!.doc.blocks).join("\n")).toContain("Never");
  });

  it("numbers by the alphabet where that is asked for, also in the Word file", () => {
    const doc = DocumentBuilder.create()
      .sources(["Їжак", "Ґудзь", "Гущак"].map((family) => ({ tag: family, type: "book", title: "Річки", author: [{ family }] })))
      .citationStyle("dstu", { order: "alphabet" })
      .paragraph("A ").citation("Їжак").text(" b ").citation("Ґудзь").text(" c ").citation("Гущак")
      .end().bibliography({ heading: false })
      .build();
    for (const d of [doc, runImport(writeDocx(doc).bytes).doc]) {
      expect(d.citationSettings).toMatchObject({ style: "dstu", order: "alphabet" });
      expect(texts(displayDocument(d).doc.blocks).slice(0, 4)).toEqual(["A [3] b [2] c [1]", "1.\tГущак Річки.", "2.\tҐудзь Річки.", "3.\tЇжак Річки."]);
    }
  });

  it("has no number before its heading, nor has any heading that is told so", () => {
    const doc = DocumentBuilder.create()
      .numberHeadings()
      .paragraph("Preface").withStyle("Heading1").clearList()
      .paragraph("Aims").withStyle("Heading1")
      .end().bibliography()
      .build();
    for (const d of [doc, runImport(writeDocx(doc).bytes).doc]) {
      const marks = listMarkers(d);
      const headings = d.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.namedStyle === "Heading1" ? [[marks.get(b.id), textOfRuns(b.runs)]] : []));
      expect(headings).toEqual([[undefined, "Preface"], ["1", "Aims"], [undefined, "References"]]);
    }
  });

  it("gives a source without a tag one, and warns about a tag without a source", () => {
    const b = DocumentBuilder.create();
    const doc = b
      .sources({ tag: "", type: "book", title: "Slow rivers", author: [{ family: "Reed" }], year: "2021" })
      .paragraph().citation("Nobody1999")
      .end().bibliography({ heading: false })
      .build();
    expect(Object.keys(doc.sources!)).toEqual(["Reed2021"]);
    expect(b.warnings.map((w) => w.code)).toEqual(["source-missing:Nobody1999"]);
    expect(doc.blocks.map((x) => x.kind).slice(0, 2)).toEqual(["paragraph", "custom"]);
  });
});
