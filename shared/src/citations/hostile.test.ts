// Files and operations that nobody wrote by hand: they must stay harmless, and take no longer
// than their size allows.
import { afterEach, describe, expect, it, vi } from "vitest";
import { compareDocuments } from "../compare";
import { displayDocument } from "../display";
import { buildInstruction, parseFieldSpec } from "../fieldEval";
import { parseFieldInstruction } from "../fields";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, Document, FieldDef, Paragraph } from "../model/document";
import { mergeDocuments } from "../model/merge";
import { applyOp } from "../model/ops";
import { applyOps } from "../replay";
import { textOfRuns } from "../model/text";
import {
  bibliographyHeading, CITATION_STYLES, createCitationFormatter, duplicateSources, formatBibliography, formatCitation, makeTag, parseCslJson, plainText,
  readSources, sentenceCase, sourcesOf, titleCase, toBibtex, toCslJson, type CitationItem, type CitationStyleId, type Source,
} from "./index";
import { BIBLIOGRAPHY_BLOCK, deriveCitations } from "./derive";

const STYLES = CITATION_STYLES.map((s) => s.id);
/** Most of this takes a few ms, and nothing much more than a second. Work that grows with the
 *  square takes minutes. In ms that the processor works for this process, not of the clock: on a
 *  busy computer everything waits. */
const LIMIT = 4000;
const cpu = (): number => {
  const { user, system } = process.cpuUsage();
  return (user + system) / 1000;
};
/** How many times slower this computer is, right now, than one on which this takes 200 ms. */
function pace(): number {
  const from = cpu();
  for (let i = 0; i < 20; i++) "a-$".repeat(70_000).replace(/[-$]/g, (c) => `\\${c}`);
  return Math.max(1, (cpu() - from) / 200);
}
vi.setConfig({ testTimeout: 600_000 }); // of many such calls in one test, on a busy computer
afterEach(() => new Promise((resolve) => setTimeout(resolve))); // vitest gives up on a worker that never answers
function quickly<T>(work: () => T): T {
  for (let left = 2; ; left--) {
    const from = cpu();
    const out = work();
    const took = cpu() - from;
    if (took < LIMIT) return out;
    const allowed = LIMIT * pace();
    if (took >= allowed && left > 0) continue;
    expect(took).toBeLessThan(allowed);
    return out;
  }
}
const times = <T>(n: number, make: (i: number) => T): T[] => Array.from({ length: n }, (_, i) => make(i));

const paragraph = (id: string, text: string, fieldId?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...(fieldId ? { fieldId } : {}) } }], style: { ...DEFAULT_PARA_STYLE },
});
const cites = (id: string, items: CitationItem[]): FieldDef => ({ id, instruction: "", name: "CITATION", kind: "builtin", spec: { type: "CITATION", items } });
const list = (id: string, data: unknown = {}): Block => ({ kind: "custom", id, revision: 0, customType: BIBLIOGRAPHY_BLOCK, data });
const record = (sources: Source[]): Record<string, Source> => Object.fromEntries(sources.map((s) => [s.tag, s]));
const documentOf = (sources: Source[], citations: CitationItem[][], more: Partial<Document> = {}, lists = 1): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, margin: { top: 50, right: 50, bottom: 50, left: 50 }, headerPx: 20, footerPx: 20 } as unknown as Document["section"],
  blocks: [...citations.map((_, i) => paragraph(`p${i}`, "(?)", `f${i}`)), ...times(lists, (i) => list(`b${i}`))],
  sources: record(sources),
  fields: Object.fromEntries(citations.map((items, i) => [`f${i}`, cites(`f${i}`, items)])),
  ...more,
});
const shown = (doc: Document): string => displayDocument(doc).doc.blocks.map((b) => (b.kind === "paragraph" ? (displayDocument(doc).shown.get(b.id) ?? textOfRuns(b.runs)) : "")).join("\n");

const LONG = 100_000;
const spaces = " ".repeat(LONG);
const digits = "1".repeat(LONG);

describe("text that regular expressions could get lost in", () => {
  const texts = {
    spaces: `a${spaces}b`, digits, "digits and a mark": `${digits}!`, dashes: "-".repeat(LONG), "digits and dashes": "1-".repeat(LONG / 2), commas: ",".repeat(LONG), marks: `A${"’".repeat(LONG)}1A`,
    dots: `${".".repeat(LONG)}x`, quotes: `A${"\"".repeat(LONG)}x`, tags: "<i ".repeat(LONG / 3), braces: "{".repeat(LONG), backslashes: "\\".repeat(LONG), accents: "\\'".repeat(LONG / 2), dollars: "$".repeat(LONG - 1),
    lines: "\n".repeat(LONG), "spaced dashes": `1${spaces}–${spaces}`, "capital letters": "A".repeat(LONG), "a url": `http://${"a.".repeat(LONG / 2)}`,
  };
  for (const [name, text] of Object.entries(texts)) {
    it(`${name}: every reader`, () => {
      for (const file of [text, `@book{a, title = {${text}}, pages = {${text}}, author = {${text}}}`, `@book{${text}`, `@book{a, title = ${text}`, `TY  - BOOK\nTI  - ${text}\nSP  - ${text}\nAU  - ${text}\nER  - `, `TY  - BOOK\nTI  - a\n${text}`, JSON.stringify([{ type: "book", title: text, page: text, author: [{ family: text, given: text }] }])]) {
        quickly(() => readSources(file));
      }
    });
    it(`${name}: every style, and writing it`, () => {
      const name = { family: text, given: text, suffix: text };
      const all = (["book", "chapter", "article", "webpage", "thesis", "law", "standard", "report", "conference", "other"] as const).map((type, i): Source => ({
        tag: `s${i}`, type, title: text, containerTitle: text, pages: text, edition: text, volume: text, issue: text, number: text, publisher: text, year: text, DOI: text, URL: text, genre: text, author: [name], editor: [name], translator: [name],
      }));
      const items = all.map((s): CitationItem => ({ tag: s.tag, locator: text, prefix: text, suffix: text, volume: text }));
      for (const style of STYLES) {
        quickly(() => formatBibliography(record(all), { style }));
        quickly(() => formatCitation(items, record(all), { style }));
      }
      // One by one: all of them are 17 million characters, which takes seconds as it should.
      for (const s of all) quickly(() => toBibtex([s]));
      quickly(() => toCslJson(all));
      quickly(() => [titleCase(text), sentenceCase(text)]);
      quickly(() => duplicateSources(all));
    });
    it(`${name}: a citation field`, () => {
      quickly(() => parseFieldSpec(parseFieldInstruction(` CITATION ${text} \\p "${text}" \\m ${text} `), DEFAULT_CHAR_STYLE));
    });
  }

  it("names that double each other in BibTeX", () => {
    const file = times(60, (i) => `@string{a${i + 1} = a${i} # a${i}}`).join("\n");
    const { sources } = quickly(() => readSources(`@string{a0 = {lol}}\n${file}\n@book{x, title = a60, year = 2020}`));
    expect(sources[0]!.title!.length).toBeLessThan(2_000_000);
  });

  it("entries that all take a long field from one other", () => {
    const text = "x ".repeat(LONG / 2);
    const file = `@proceedings{all, title = {${text}}, publisher = {${text}}, address = {${text}}, year = 2020}\n${times(3000, (i) => `@inproceedings{p${i}, title = {T${i}}, crossref = {all}}`).join("\n")}`;
    const { sources } = quickly(() => readSources(file));
    expect(sources).toHaveLength(3001);
    expect(JSON.stringify(sources).length).toBeLessThan(20 * file.length);
  });

  it("lists in lists in CSL-JSON", () => {
    expect(readSources(`[{"type":"book","title":${"[".repeat(5000)}"a"${"]".repeat(5000)}}]`)).toMatchObject({ sources: [] });
    expect(parseCslJson('[{"title":["A title"],"issued":{"raw":"2020-99-99"}},{"title":"B","issued":{"date-parts":[[2020,2,99]]}}]')).toMatchObject([{ title: "A title", year: "2020" }, { title: "B", year: "2020", month: 2 }]);
    expect(JSON.stringify(parseCslJson('[{"title":"A","issued":{"raw":"2020-99-99"}}]'))).not.toContain("99");
  });
});

describe("many of everything", () => {
  const many = 5000;
  const alike = times(many, (i): Source => ({ tag: `t${i}`, type: "book", title: `Title ${i}`, year: "2020", author: times(4, (k) => ({ family: k < 3 ? "Smith" : `Other${i}`, given: `${String.fromCharCode(65 + (i % 26))}. ${i}` })) }));

  for (const style of STYLES) {
    it(`${style}: thousands of sources by the same people, each cited`, () => {
      const doc = documentOf(alike, alike.map((s) => [{ tag: s.tag }]), { citationSettings: { style } });
      expect(quickly(() => shown(doc)).length).toBeGreaterThan(many * 4);
    });

    it(`${style}: papers that share ten thousand authors`, () => {
      const authors = times(10_000, (i) => ({ family: `Family${i}`, given: `G${i}` }));
      const papers = times(5, (i): Source => ({ tag: `t${i}`, type: "article", title: `Paper ${i}`, year: "2020", containerTitle: "Journal", author: [...authors, { family: `Last${i}` }] }));
      const doc = documentOf(papers, times(1000, (i) => [{ tag: `t${i % 5}` }]), { citationSettings: { style } });
      expect(quickly(() => shown(doc)).length).toBeLessThan(5_000_000);
    });
  }

  it("a citation of thousands of sources, and thousands of times the same one", () => {
    const items = alike.map((s) => ({ tag: s.tag }));
    for (const style of STYLES) {
      quickly(() => shown(documentOf(alike, [items], { citationSettings: { style } })));
      quickly(() => shown(documentOf(alike.slice(0, 1), [times(many, () => ({ tag: "t0" }))], { citationSettings: { style } })));
    }
    const text = quickly(() => buildInstruction({ type: "CITATION", items }));
    expect(quickly(() => parseFieldSpec(parseFieldInstruction(text), DEFAULT_CHAR_STYLE))).toEqual({ type: "CITATION", items, lcid: "1033" });
  });

  it("a long name or title that is cited again and again", () => {
    const long = "word ".repeat(20_000);
    for (const source of [{ title: long }, { title: "T", author: [{ literal: long }] }, { title: "T", author: [{ family: "A" }], year: long }]) {
      for (const style of STYLES) {
        const doc = documentOf([{ tag: "a", type: "book", ...source }], times(3000, () => [{ tag: "a" }]), { citationSettings: { style } });
        expect(quickly(() => shown(doc)).length).toBeLessThan(10_000_000);
      }
    }
  });

  it("one citation that is shown again and again", () => {
    const doc = documentOf(alike.slice(0, 1000), [alike.slice(0, 1000).map((s) => ({ tag: s.tag }))]);
    const all = { ...doc, blocks: times(3000, (i) => paragraph(`p${i}`, "(?)", "f0")) };
    expect(quickly(() => shown(all)).length).toBeLessThan(10_000_000);
  });

  it("list after list of the same sources", () => {
    const doc = documentOf(alike.slice(0, 2000), alike.slice(0, 2000).map((s) => [{ tag: s.tag }]), {}, 2000);
    const blocks = quickly(() => displayDocument(doc).doc.blocks);
    expect(blocks.length).toBeLessThan(50_000);
    // The first is always whole.
    expect(blocks.filter((b) => b.id.startsWith("b0#"))).toHaveLength(2000);
  });

  it("finding doubles, naming, adding and merging", () => {
    const same = times(many, (i): Source => ({ tag: `x${i}`, type: "book", title: "One title", year: "2020", author: [{ family: "Smith" }], DOI: `10.1/${i}` }));
    expect(quickly(() => duplicateSources(alike))).toEqual([]);
    expect(quickly(() => duplicateSources(same))).toEqual([]);
    const { sources } = quickly(() => readSources(times(many, (i) => `TY  - BOOK\nTI  - ${i}\nAU  - Smith, J\nPY  - 2020\nER  - `).join("\n")));
    expect(new Set(sources.map((s) => s.tag)).size).toBe(many);
    expect(quickly(() => toBibtex(times(many, () => ({ tag: "a", type: "book", title: "T" })))).match(/@book/g)).toHaveLength(many);
    const [a, b] = [documentOf(alike, []), documentOf(alike.map((s) => ({ ...s, title: `${s.title} again` })), [])];
    expect(Object.keys(quickly(() => mergeDocuments(a, b)).doc.sources ?? {})).toHaveLength(2 * many);
    quickly(() => compareDocuments(a, b));
    quickly(() => applyOps(documentOf([], []), alike.slice(0, 2000).map((source) => ({ type: "setSource", tag: source.tag, source }))));
  });
});

describe("what is not a source or a citation", () => {
  const BAD: unknown[] = [null, undefined, 7, "text", true, [], [null], [[]], {}, { a: 1 }, NaN, -1, 1e999, "\u0000\u0001", "\uD800"];
  const FIELDS = ["tag", "type", "title", "author", "editor", "translator", "containerTitle", "publisher", "publisherPlace", "year", "month", "day", "volume", "issue", "pages", "edition", "DOI", "ISBN", "URL", "accessed", "number", "genre", "language", "guid", "carried"];
  const whole: Source = { tag: "a", type: "article", title: "T", containerTitle: "J", year: "2020", month: 2, day: 3, author: [{ family: "A" }, { family: "B" }], editor: [{ family: "E" }], accessed: { year: "2021" } };
  const everything = (doc: Document): void => {
    const d = deriveCitations(doc);
    expect(STYLES).toContain(d.style);
    for (const e of d.entries) expect(typeof plainText(e.text)).toBe("string");
    expect(shown(doc)).not.toMatch(/undefined|\[object|native code|NaN/);
    compareDocuments(doc, documentOf([whole], [[{ tag: "a" }]]));
    compareDocuments(documentOf([whole], [[{ tag: "a" }]]), doc);
    mergeDocuments(doc, documentOf([whole], [[{ tag: "a" }]]));
    mergeDocuments(documentOf([whole], [[{ tag: "a" }]]), doc);
  };

  it("in any field of a source, and as the source itself", () => {
    for (const style of STYLES) {
      for (const bad of BAD) {
        for (const field of FIELDS) everything({ ...documentOf([], [[{ tag: "a" }]], { citationSettings: { style } }), sources: { a: { ...whole, [field]: bad } as Source } });
        for (const names of [[bad], [{ family: bad, given: bad, suffix: bad, literal: bad }]]) everything({ ...documentOf([], [[{ tag: "a" }]], { citationSettings: { style } }), sources: { a: { ...whole, author: names, editor: names } as Source } });
        everything({ ...documentOf([], [[{ tag: "a" }]], { citationSettings: { style } }), sources: { a: bad as Source } });
      }
    }
  });

  it("as sources, settings, items, or the data of a list", () => {
    for (const bad of BAD) {
      everything({ ...documentOf([], [[{ tag: "a" }]]), sources: bad } as Document);
      for (const settings of [bad, { style: bad }, { style: "constructor" }, { style: "a style of later" }, { style: "apa", word: bad }]) everything({ ...documentOf([whole], [[{ tag: "a" }]]), citationSettings: settings } as Document);
      for (const items of [bad, [bad], [{ tag: bad }], [{ tag: "a", locator: bad, prefix: bad, suffix: bad, volume: bad }]]) {
        const doc = documentOf([whole], [items as CitationItem[]]);
        everything(doc);
        expect(typeof buildInstruction(doc.fields!["f0"]!.spec!)).toBe("string");
      }
      everything({ ...documentOf([whole], [[{ tag: "a" }]]), blocks: [paragraph("p", "(?)", "f0"), list("b", bad)] });
    }
  });

  it("a style that isn't one is written as the usual one", () => {
    const doc = documentOf([whole], [[{ tag: "a" }]], { citationSettings: { style: "of later" as CitationStyleId } });
    expect(shown(doc)).toContain("(A & B, 2020)");
    expect(plainText(createCitationFormatter({ a: whole }, { style: "toString" as CitationStyleId }).citation([{ tag: "a" }]))).toBe("(A & B, 2020)");
  });

  it("names that every object has", () => {
    for (const tag of ["constructor", "toString", "__proto__", "hasOwnProperty", "valueOf"]) {
      const cited = documentOf([], [[{ tag }]]);
      everything(cited);
      expect(shown(cited)).toContain("(?)"); // its own text: there is no such source
      const added = applyOp(cited, { type: "setSource", tag, source: { ...whole, tag } });
      expect(shown(added.doc)).toContain("(A & B, 2020)");
      expect(sourcesOf(added.doc).size).toBe(1);
      expect(sourcesOf(applyOp(added.doc, added.inverse).doc).size).toBe(0);
      expect(applyOp({ ...cited, sources: undefined } as unknown as Document, { type: "setSource", tag, source: null }).inverse).toMatchObject({ source: null });
      expect(readSources(`@${tag.replace(/_/g, "")}{${tag}, title = ${tag}, ${tag} = 1, langid = {${tag}}, month = ${tag}}`).sources).toMatchObject([{ type: "other", title: tag }]);
      expect(readSources(`@book{a, title = {\\${tag.replace(/_/g, "")} x}}`).sources[0]!.title).not.toContain("native");
      expect(readSources(`TY  - ${tag}\nTI  - a\nER  - `).sources).toMatchObject([{ type: "other" }]);
      expect(readSources(JSON.stringify([{ type: tag, title: "a" }])).sources).toMatchObject([{ type: "other" }]);
      expect(typeof bibliographyHeading("apa", tag)).toBe("string");
    }
    expect(makeTag({ ...whole, tag: "" }, new Set(["A2020"]))).toBe("A2020-2");
  });
});
