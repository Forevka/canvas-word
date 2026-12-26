import { describe, expect, it } from "vitest";
import { parseBibtex, toBibtex } from "./bibtex";
import { parseCslJson, toCslJson } from "./csljson";
import { parseRis } from "./ris";
import { duplicateSources, findSource, matchesSource, mergeSources, parseSources, readSources, sameSource } from "./sources";
import { makeTag, sharedTag } from "./tags";
import type { Source } from "./types";

describe("BibTeX", () => {
  it("reads an article", () => {
    expect(
      parseBibtex(`% a comment
@article{walker2017,
  author    = {Walker, Matthew P. and Stickgold, Robert},
  title     = "Sleep, memory, and plasticity",
  journal   = {Annual Review of Psychology},
  year      = 2006,
  volume    = 57, number = {1},
  pages     = {139--166},
  month     = jan,
  doi       = {https://doi.org/10.1146/annurev.psych.56.091103.070307}
}`),
    ).toEqual([
      {
        tag: "walker2017", type: "article", title: "Sleep, memory, and plasticity", author: [{ family: "Walker", given: "Matthew P." }, { family: "Stickgold", given: "Robert" }],
        containerTitle: "Annual Review of Psychology", year: "2006", month: 1, volume: "57", issue: "1", pages: "139-166", DOI: "10.1146/annurev.psych.56.091103.070307",
      },
    ]);
  });
  it("reads accents however they are written", () => {
    const names = parseBibtex(String.raw`@book{a, author = {G{\"o}del, Kurt and Erd\H{o}s, P{\'a}l and Mart{\'\i}nez, Jos\'e and {\O}rsted, Hans and \v{C}apek, Karel and Fran\c{c}ois Vi\`ete and {\L}ukasiewicz, Jan}, title = {Stra{\ss}e \& Wege}}`)[0]!;
    expect(names.author!.map((n) => n.family)).toEqual(["Gödel", "Erdős", "Martínez", "Ørsted", "Čapek", "Viète", "Łukasiewicz"]);
    expect(names.author![1]!.given).toBe("Pál");
    expect(names.title).toBe("Straße & Wege");
  });
  it("reads names in every order", () => {
    const of = (text: string): unknown => parseBibtex(`@book{a, title={T}, author={${text}}}`)[0]!.author;
    expect(of("Ludwig van Beethoven")).toEqual([{ given: "Ludwig", family: "van Beethoven" }]);
    expect(of("King, Jr., Martin Luther")).toEqual([{ family: "King", suffix: "Jr.", given: "Martin Luther" }]);
    expect(of("{World Health Organization} and Ann Smith and others")).toEqual([{ literal: "World Health Organization" }, { given: "Ann", family: "Smith" }, { literal: "others" }]);
    expect(toBibtex(parseBibtex("@book{a, title={T}, author={Smith, Ann and others}}"))).toContain("author = {Smith, Ann and others}");
    expect(of("{Barnes and Noble}")).toEqual([{ literal: "Barnes and Noble" }]);
    expect(of("Шевченко, Тарас")).toEqual([{ family: "Шевченко", given: "Тарас" }]);
  });
  it("puts @string in, and joins with #", () => {
    expect(parseBibtex(`@string{ jep = "Journal of " } @string(x = {Sleep}) @article{a, title = {T}, journal = jep # x # { Research}}`)[0]!.containerTitle).toBe("Journal of Sleep Research");
  });
  it("keeps the capitals in braces where a title has them", () => {
    const title = (t: string): string => parseBibtex(`@book{a, title = {${t}}}`)[0]!.title!;
    expect(title("A History of {France} and the {DNA} of {B}ayesian Models")).toBe("A history of France and the DNA of Bayesian models");
    expect(title("A History of France")).toBe("A History of France");
    expect(title("{A History of France}")).toBe("A History of France");
  });
  it("tells the kinds of entries apart", () => {
    const list = parseBibtex(`@inproceedings{p, title={P}, booktitle={Proc}, crossref={c}} @proceedings{c, title={Proceedings of C}, year=2019, publisher={ACM}}
      @phdthesis{t, title={T}, school={Uni}} @mastersthesis{m, title={M}, school={Uni}} @techreport{r, title={R}, institution={I}, number={7}}
      @misc{w, title={W}, howpublished={\\url{https://example.org/a_b}}, urldate={2024-03-05}} @online{x, title={X}, date={2020-06}}`);
    expect(list.map((s) => s.type)).toEqual(["conference", "book", "thesis", "thesis", "report", "webpage", "webpage"]);
    expect(list[0]).toMatchObject({ year: "2019", publisher: "ACM" });
    expect(list[3]!.genre).toBe("Master's thesis");
    expect(list[4]).toMatchObject({ publisher: "I", number: "7" });
    expect(list[5]).toMatchObject({ URL: "https://example.org/a_b", accessed: { year: "2024", month: 3, day: 5 } });
    expect(list[6]).toMatchObject({ year: "2020", month: 6 });
  });
  it("gets past what is broken", () => {
    expect(parseBibtex(`@book{bad, title = {Never closed @ @book{ok, title={Fine}}`).length).toBeLessThanOrEqual(1);
    expect(parseBibtex(`@article{bad title {x}} @book{ok, title={Fine}}`).map((s) => s.tag)).toEqual(["ok"]);
    expect(parseBibtex("just some text, me@example.org")).toEqual([]);
    expect(parseBibtex("@book{a, title={One}} @book{a, title={Two}}").map((s) => s.tag)).toEqual(["a", "a-2"]);
  });
  it("comes back the same after export", () => {
    const list: Source[] = [
      { tag: "a", type: "article", title: "Sleep & {memory}: 50% of DNA_x", author: [{ family: "Gödel", given: "Kurt" }, { literal: "Research and Development Group" }], containerTitle: "J. Sleep", year: "2020", month: 3, day: 4, volume: "5", issue: "2", pages: "1-9", DOI: "10.1/x_y" },
      { tag: "b", type: "chapter", title: "One", editor: [{ family: "King", given: "M.", suffix: "Jr." }], containerTitle: "Whole", publisher: "P", publisherPlace: "Kyiv", year: "2019", edition: "2" },
      { tag: "c", type: "webpage", title: "Page", containerTitle: "Site", URL: "https://example.org/a_b?c=1&d=2", accessed: { year: "2024", month: 1, day: 2 } },
      { tag: "d", type: "thesis", title: "T", genre: "Master's thesis", publisher: "Uni", year: "2001", language: "uk" },
      { tag: "e", type: "report", title: "R", publisher: "I", number: "TR-7", year: "2001" },
      { tag: "f", type: "webpage", title: "No address", containerTitle: "Site", publisher: "P" },
      { tag: "g", type: "law", title: "Про освіту", number: "2145-VIII", genre: "Закон", containerTitle: "Відомості", URL: "https://example.org/2145--19", year: "2017" },
      { tag: "h", type: "standard", title: "ISO -- $5 ~ ``x''", number: "8302:2015", publisher: "ISO" },
      { tag: "i", type: "article", title: "T", containerTitle: "J", DOI: "10.1002/(SICI)1097--4571_x<1::AID>3.0.CO;2-O" },
      { tag: "j", type: "other", title: "T", containerTitle: "Whole", publisher: "P", URL: "https://example.org" },
    ];
    expect(parseBibtex(toBibtex(list))).toEqual(list);
  });
});

describe("RIS", () => {
  it("reads records", () => {
    const list = parseRis("\uFEFFTY  - JOUR\r\nAU  - Smith, John A.\r\nAU  - Lee, Ann\r\nTI  - Sleep and\r\n memory\r\nJO  - Sleep Research\r\nPY  - 2019\r\nDA  - 2019/05/12/\r\nVL  - 12\r\nIS  - 3\r\nSP  - 45\r\nEP  - 67\r\nDO  - 10.1000/sr.12\r\nER  - \r\n\r\nTY  - CHAP\r\nA1  - World Health Organization\r\nT1  - Part\r\nT2  - Whole\r\nA2  - Roe, R.\r\nPB  - Press\r\nCY  - Kyiv\r\nPY  - 2020///\r\nSN  - 978-1\r\nER  -\r\n");
    expect(list).toEqual([
      { tag: "Smith2019", type: "article", title: "Sleep and memory", author: [{ family: "Smith", given: "John A." }, { family: "Lee", given: "Ann" }], containerTitle: "Sleep Research", year: "2019", month: 5, day: 12, volume: "12", issue: "3", pages: "45-67", DOI: "10.1000/sr.12" },
      { tag: "World2020", type: "chapter", title: "Part", author: [{ literal: "World Health Organization" }], editor: [{ family: "Roe", given: "R." }], containerTitle: "Whole", publisher: "Press", publisherPlace: "Kyiv", year: "2020", ISBN: "978-1" },
    ]);
  });
  it("reads a last record that isn't ended", () => {
    expect(parseRis("TY  - BOOK\nTI  - T\nBT  - T")).toEqual([{ tag: "T", type: "book", title: "T" }].map((s) => ({ ...s, tag: "Source" })));
  });
});

describe("CSL-JSON", () => {
  it("reads items, and writes them again", () => {
    const list = parseCslJson(JSON.stringify([
      { id: "http://zotero.org/users/1/items/AB", type: "article-journal", title: "On <i>E. coli</i>", author: [{ family: "Berg", given: "A.", "non-dropping-particle": "van den" }, { literal: "WHO" }], "container-title": "J", issued: { "date-parts": [["2020", 3, 4]] }, page: "1-2", volume: 5, DOI: "10.1/A" },
      { id: "smith", type: "webpage", title: "P", URL: "https://example.org", accessed: { "date-parts": [[2021, 2]] }, issued: { raw: "2020-01" } },
    ]));
    expect(list[0]).toEqual({ tag: "van2020", type: "article", title: "On E. coli", author: [{ family: "van den Berg", given: "A." }, { literal: "WHO" }], containerTitle: "J", year: "2020", month: 3, day: 4, pages: "1-2", volume: "5", DOI: "10.1/A" });
    expect(list[1]).toEqual({ tag: "smith", type: "webpage", title: "P", URL: "https://example.org", accessed: { year: "2021", month: 2 }, year: "2020", month: 1 });
    expect(parseCslJson(JSON.stringify(toCslJson(list)))).toEqual(list);
  });
});

describe("any file", () => {
  it("is read by what it holds", () => {
    expect(parseSources('[{"type":"book","title":"T"}]')[0]!.type).toBe("book");
    expect(parseSources("TY  - BOOK\nTI  - T\nER  - ")[0]!.type).toBe("book");
    expect(parseSources("@book{a, title={T}}")[0]!.tag).toBe("a");
    expect(parseSources("[broken")).toEqual([]);
  });
  it("keeps an entry with only a DOI or an address, and counts those with nothing", () => {
    const files = [
      "@misc{a, doi={10.5555/a}} @misc{b, url={https://example.org/b}} @misc{c, note={Ask Ann}} @comment{x} @string{y = {z}}",
      "TY  - JOUR\nDO  - 10.5555/a\nER  - \nTY  - ELEC\nUR  - https://example.org/b\nER  - \nTY  - GEN\nN1  - Ask Ann\nER  - ",
      JSON.stringify([{ type: "article", DOI: "10.5555/a" }, { type: "webpage", URL: "https://example.org/b" }, { note: "Ask Ann" }]),
    ];
    for (const f of files) {
      const { sources, skipped } = readSources(f);
      expect(sources.map((s) => s.DOI ?? s.URL)).toEqual(["10.5555/a", "https://example.org/b"]);
      expect(skipped).toBe(1);
      expect(parseSources(f)).toEqual(sources);
    }
    expect(readSources("[broken")).toEqual({ sources: [], skipped: 0 });
  });
});

describe("a list of sources", () => {
  const a: Source = { tag: "a", type: "article", title: "Sleep", year: "2020", author: [{ family: "Smith" }], DOI: "10.1/AB" };
  const b: Source = { tag: "b", type: "article", title: "Sleep.", year: "2021", DOI: "https://doi.org/10.1/ab", pages: "1-2" };
  const c: Source = { tag: "c", type: "article", title: "SLEEP", year: "2020", author: [{ family: "Smith" }] };
  it("finds doubles and puts them together", () => {
    expect(duplicateSources([a, b]).map((g) => g.map((s) => s.tag))).toEqual([["a", "b"]]);
    expect(duplicateSources([a, c])).toHaveLength(1);
    expect(duplicateSources([a, { ...c, year: "1999" }])).toHaveLength(0);
    expect(mergeSources([a, b])).toMatchObject({ tag: "a", year: "2020", pages: "1-2" });
    expect(mergeSources([{ ...a, withCitation: true }, b])).not.toHaveProperty("withCitation");
    expect(mergeSources([{ ...a, withCitation: true }, { ...b, withCitation: true }])).toHaveProperty("withCitation", true);
  });
  it.each<[string, Omit<Source, "tag">, Partial<Source>, Partial<Source>]>([
    ["laws of one title", { type: "law", title: "Про внесення змін до деяких законодавчих актів України", year: "2017" }, { number: "2145-VIII" }, { number: "1774-VIII" }],
    ["volumes", { type: "book", title: "Collected works", author: [{ family: "Smith" }], year: "2020" }, { volume: "1" }, { volume: "2" }],
    ["pages of two websites", { type: "webpage", title: "About us" }, { containerTitle: "WHO" }, { containerTitle: "UNICEF" }],
    ["addresses", { type: "webpage", title: "About us" }, { URL: "https://who.int/about" }, { URL: "https://unicef.org/about" }],
    ["introductions", { type: "chapter", title: "Introduction", author: [{ family: "Lee" }], year: "2015" }, { containerTitle: "Rivers" }, { containerTitle: "Roads" }],
    ["editorials", { type: "article", title: "Editorial", year: "2019", containerTitle: "Nature" }, { issue: "7737", month: 1, day: 3 }, { month: 1, day: 10 }],
    ["books of one title", { type: "book", title: "Annual report", year: "2020" }, { publisher: "North" }, { publisher: "South" }],
    ["ISBNs", { type: "book", title: "Atlas", year: "2020" }, { ISBN: "978-0-306-40615-7" }, { ISBN: "978-3-16-148410-0" }],
  ])("tells apart what only looks alike: %s", (_what, both, x, y) => {
    const [one, two]: Source[] = [{ tag: "x", ...both, ...x }, { tag: "y", ...both, ...y }];
    const vague: Source = { tag: "z", ...both };
    expect(sameSource(one!, two!)).toBe(false);
    expect(duplicateSources([one!, two!])).toEqual([]);
    expect(findSource([one!], two!)).toBeUndefined();
    // One that says less can be either: it is taken for the only one there is, but not for one of two.
    expect(sameSource(one!, vague)).toBe(true);
    expect(findSource([one!], vague)).toBe(one);
    expect(findSource([one!, two!], vague)).toBeUndefined();
    expect(findSource([one!, two!, vague], { ...vague })).toBe(vague);
    expect(duplicateSources([vague, one!, two!])).toEqual([[vague, one]]);
  });
  it("knows a work that is written in another way", () => {
    const book: Source = { tag: "a", type: "book", title: "Atlas", year: "2020", ISBN: "0-306-40615-2", URL: "http://www.example.org/atlas/", pages: "1–20" };
    expect(sameSource(book, { ...book, ISBN: "978-0-306-40615-7", URL: "https://example.org/atlas", pages: "1-20" })).toBe(true);
    const law: Source = { tag: "a", type: "law", title: "On education", year: "2017", number: "2145-VIII" };
    for (const number of ["№ 2145-VIII", "No. 2145-VIII"]) expect(sameSource(law, { ...law, number })).toBe(true);
    expect(sameSource(law, { ...law, number: "№ 2146-VIII" })).toBe(false);
  });
  it("finds no work twice that `sameSource` tells apart", () => {
    let n = 7;
    const some = <T>(from: T[]): T => from[(n = (n * 48271) % 2147483647) % from.length]!;
    const made = Array.from({ length: 400 }, (_, i): Source => ({
      tag: `t${i}`, type: "book", title: some(["A", "B"]), year: "2020",
      ...Object.fromEntries((["DOI", "volume", "ISBN", "containerTitle"] as const).flatMap((k) => (some([0, 1]) ? [[k, some(["1", "2"])]] : []))),
    }));
    for (const group of duplicateSources(made)) for (const x of group) for (const y of group) if (!x.DOI || !y.DOI) expect(sameSource(x, y)).toBe(true);
  });
  it("is searched by words", () => {
    expect(matchesSource(a, "smi 2020")).toBe(true);
    expect(matchesSource(a, "smi 2021")).toBe(false);
  });
  it("gives tags that nothing else has", () => {
    expect(makeTag({ ...a, tag: "" }, new Set(["Smith2020"]))).toBe("Smith2020-2");
    expect(makeTag({ tag: "", type: "book", title: "The origin", author: [{ family: "Іваненко" }], year: "2001" }, new Set())).toBe("Іваненко2001");
    expect(makeTag({ tag: "", type: "book" }, new Set(), 'a "b" \\c')).toBe("abc");
  });
  it("gives one work the same tag everywhere, and two works never one, where others add sources too", () => {
    const tag = sharedTag({ ...a, tag: "" });
    expect(tag).toMatch(/^Smith2020-[0-9a-z]{7}$/);
    expect(sharedTag({ ...a, tag })).toBe(tag);
    expect(sharedTag({ DOI: a.DOI!, author: [{ family: "Smith" }], year: "2020", title: "Sleep", withCitation: true, guid: "{1}", tag: "", type: "article" })).toBe(tag);
    expect(sharedTag({ ...a, tag: "", title: "Another one" })).not.toBe(tag);
    const long = [{ ...a, tag: "x".repeat(90) }, { ...a, tag: "x".repeat(90), title: "Another one" }].map(sharedTag);
    expect(new Set(long.map((t) => makeTag(a, new Set(), t))).size).toBe(2);
  });
});
