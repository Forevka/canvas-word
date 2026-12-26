import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { CharStyle, Paragraph } from "@cw/shared";
import type { InlineFragment, Page, PlacedBlock } from "../layout/layoutTree";
import { createSpelling, withoutDeleted, wordsOf, type SpellcheckOptions } from "./spellcheck";
import { dictionaryFor, ranked } from "./local";

vi.mock("../layout/geometry", () => ({ xWithinFrag: (f: InlineFragment, offset: number) => f.x + (offset - f.startOffset) * 10 }));

const style = {} as CharStyle;
const para = (id: string, ...runs: (string | [string, Partial<CharStyle>])[]): Paragraph =>
  ({ kind: "paragraph", id, style: {}, runs: runs.map((r) => (typeof r === "string" ? { text: r, style } : { text: r[0], style: r[1] as CharStyle })) }) as unknown as Paragraph;
const texts = (p: Paragraph): string[] => wordsOf(p, "en").map((w) => w.text);

describe("which words are checked", () => {
  it("takes words apart at spaces, punctuation and hyphens, but not at apostrophes", () => {
    expect(texts(para("p", "Well-known, isn't it? “Ada’s” 'quoted'"))).toEqual(["Well", "known", "isn't", "it", "Ada’s", "quoted"]);
  });
  it("leaves out addresses, codes, capitals, single letters, and scripts without spaces", () => {
    expect(texts(para("p", "a@b.io https://x.org/abc www.site.com C:\\dir x42 HTML I 漢字 คำ snake_case and/or fine"))).toEqual(["and", "or", "fine"]);
  });
  it("reads a word that changes its formatting halfway, and gives its place", () => {
    expect(wordsOf(para("p", "so be", ["autiful", { bold: true }]), "en")[1]).toEqual({ start: 3, end: 12, text: "beautiful", language: "en" });
  });
  it("reads what is suggested instead of a word by itself, and no word that loses letters in the middle", () => {
    const p = para("p", "within thirty", ["fourteen", { bold: true }], " days in colour");
    expect(wordsOf(withoutDeleted(p, [{ start: 7, end: 13 }]), "en")).toEqual([[0, 6, "within"], [13, 21, "fourteen"], [22, 26, "days"], [27, 29, "in"], [30, 36, "colour"]].map(([start, end, text]) => ({ start, end, text, language: "en" })));
    expect(wordsOf(withoutDeleted(p, [{ start: 34, end: 35 }]), "en").map((w) => w.text)).toEqual(["within", "thirtyfourteen", "days", "in"]);
    expect(wordsOf(withoutDeleted(p, [{ start: 0, end: 20 }]), "en").map((w) => w.text)).toEqual(["days", "in", "colour"]);
  });
  it("leaves out a word that something hidden is part of", () => {
    expect(texts(para("p", "un", ["secret", { hidden: true }], "seen word"))).toEqual(["word"]);
  });
  it("leaves out what a field shows", () => {
    expect(texts(para("p", "Dear ", ["«Frist Name»", { fieldId: "f" }], ", hello"))).toEqual(["Dear", "hello"]);
  });
  it("uses the language of the text, and skips what is hidden or marked as no language", () => {
    const p = para("p", "one ", ["zwei ", { lang: { val: "de-DE" } }], ["none ", { lang: { val: "zxx" } }], ["gone ", { hidden: true }], ["שלום", { lang: { val: "en-US", bidi: "he-IL" } }]);
    expect(wordsOf(p, "en").map((w) => `${w.text} ${w.language}`)).toEqual(["one en", "zwei de-DE", "שלום he-IL"]);
  });
});

describe("marks on a page", () => {
  let text: Paragraph;
  let caret: { blockId: string; offset: number } | null;
  const repaint = vi.fn();
  const placed = (p: Paragraph, y = 0): PlacedBlock => {
    const t = p.runs.map((r) => r.text).join("");
    return { blockId: p.id, x: 100, y, firstLineIndex: 0, lines: [{ y: 0, height: 20, ascent: 15, fragments: [{ blockId: p.id, startOffset: 0, endOffset: t.length, text: t, style, x: 0, width: t.length * 10 }] }] } as PlacedBlock;
  };
  const page = (...blocks: PlacedBlock[]): Page => ({ index: 3, blocks }) as unknown as Page;
  const make = (opts: Partial<SpellcheckOptions> = {}) => {
    const check = vi.fn((words: string[]) => words.filter((w) => w.startsWith("x")));
    const s = createSpelling({ paragraph: (id) => (id === text.id ? text : undefined), caret: () => caret, repaint, defaultLanguage: () => "en-US" });
    s.setOptions({ check, ...opts });
    repaint.mockClear();
    return { s, check };
  };
  beforeEach(() => {
    vi.useFakeTimers();
    caret = null;
    text = para("p", "good xbad good");
  });
  afterEach(() => void vi.useRealTimers());
  const settle = () => vi.advanceTimersByTimeAsync(500);

  it("asks once for all words of a page, then marks the wrong ones", async () => {
    const { s, check } = make();
    expect(s.marks(page(placed(text)), true)).toEqual([]);
    await settle();
    expect(check.mock.calls).toEqual([[["good", "xbad"], "en-US"]]);
    expect(repaint).toHaveBeenCalledOnce();
    expect(s.marks(page(placed(text, 50)), true)).toEqual([{ pageIndex: 3, x: 150, y: 50, width: 40, height: 18 }]);
    await settle();
    expect(check).toHaveBeenCalledOnce();
    expect(s.at("p", 7)?.text).toBe("xbad");
    expect(s.at("p", 1)).toBeNull();
  });
  it("asks only about what can be seen: not other pages, nor the rest of a paragraph", async () => {
    const { s, check } = make();
    s.marks(page(placed(text)), false);
    await settle();
    expect(check).not.toHaveBeenCalled();
    const part = placed(text);
    part.lines[0]!.fragments[0]!.endOffset = 4;
    s.marks(page(part), true);
    await settle();
    expect(check.mock.calls).toEqual([[["good"], "en-US"]]);
  });
  it("doesn't mark the word being typed until the caret leaves it", async () => {
    text = para("p", "good xba");
    caret = { blockId: "p", offset: 8 };
    const { s, check } = make();
    s.marks(page(placed(text)), true);
    await settle();
    expect(check.mock.calls).toEqual([[["good"], "en-US"]]);
    s.caretMoved();
    expect(repaint).not.toHaveBeenCalled();
    caret = { blockId: "p", offset: 2 };
    s.caretMoved();
    expect(repaint).toHaveBeenCalledOnce();
    s.marks(page(placed(text)), true);
    await settle();
    expect(s.marks(page(placed(text)), true)).toHaveLength(1);
  });
  it("looks into tables, headers and footers", async () => {
    const { s } = make();
    const table = { blockId: "t", x: 0, y: 0, lines: [], table: { rows: [{ cells: [{ blocks: [placed(text)] }] }] } } as unknown as PlacedBlock;
    const p = { ...page(table), header: [placed(text)] } as Page;
    s.marks(p, true);
    await settle();
    expect(s.marks(p, true)).toHaveLength(2);
  });
  it("forgets a word that is ignored or added, and passes on what was added", async () => {
    const addWord = vi.fn();
    const { s } = make({ addWord });
    s.marks(page(placed(text)), true);
    await settle();
    await s.addWord(s.at("p", 6)!);
    expect(addWord).toHaveBeenCalledWith("xbad", "en-US");
    expect(s.marks(page(placed(text)), true)).toEqual([]);
  });
  it("marks a word again that couldn't be added", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    const { s } = make({ addWord: () => Promise.reject(new Error("offline")) });
    s.marks(page(placed(text)), true);
    await settle();
    const adding = s.addWord(s.at("p", 6)!);
    expect(s.at("p", 6)).toBeNull();
    await adding;
    expect(s.at("p", 6)?.text).toBe("xbad");
    expect(warn).toHaveBeenCalledOnce();
    warn.mockRestore();
  });
  it("keeps going when the source fails, without asking again at every paint", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    const check = vi.fn(() => Promise.reject(new Error("down")));
    const { s } = make({ check });
    for (let i = 0; i < 3; i++) {
      expect(s.marks(page(placed(text)), true)).toEqual([]);
      await settle();
    }
    expect(check).toHaveBeenCalledOnce();
    warn.mockRestore();
  });
  it("drops late answers once it is turned off", async () => {
    let answer: (w: string[]) => void = () => {};
    const { s } = make({ check: () => new Promise((r) => (answer = r)) });
    s.marks(page(placed(text)), true);
    await settle();
    s.setOptions(null);
    answer(["xbad"]);
    await settle();
    expect(s.marks(page(placed(text)), true)).toEqual([]);
    expect(s.at("p", 7)).toBeNull();
  });
  it("suggests with the apostrophe the text uses", async () => {
    const { s } = make({ suggest: (w) => (w === "dont'" ? [] : ["don't"]) });
    expect(await s.suggest({ start: 0, end: 5, text: "do’nt", language: "en" })).toEqual(["don’t"]);
  });
});

it("finds the closest dictionary for a language", () => {
  const have = ["en-US", "de", "de-CH", "pt-BR"];
  expect(["en-us", "en-GB", "de-DE", "de-CH", "pt", "fr"].map((l) => dictionaryFor(l, have))).toEqual(["en-US", "en-US", "de", "de-CH", "pt-BR", null]);
});

it("puts the likeliest correction first", () => {
  expect(ranked("teh", ["ten", "eh", "meh", "tea", "tech", "NEH", "the"])[0]).toBe("the");
  expect(ranked("becuase", ["becalm", "because", "Bertha"])[0]).toBe("because");
  expect(ranked("Pairs", ["pears", "Paris"])[0]).toBe("Paris");
});

describe("going from one wrong word to the next", () => {
  const texts = ["xa good xb", "good", "", "xc xlocked"];
  const paras = texts.map((t, i) => para(`p${i}`, t));
  const ids = paras.map((p) => p.id);
  const make = (check: SpellcheckOptions["check"] = (words) => words.filter((w) => w.startsWith("x"))) => {
    const s = createSpelling({ paragraph: (id) => paras.find((p) => p.id === id), caret: () => null, repaint: () => {}, defaultLanguage: () => "en" });
    s.setOptions({ check });
    const next = async (blockId: string, offset: number): Promise<string | null | undefined> => {
      const word = await s.next(ids, { blockId, offset }, (_, w) => w.text !== "xlocked");
      return word && `${word.blockId} ${word.text}`;
    };
    return { s, next };
  };

  it("goes through the document and round, also where nobody has looked", async () => {
    const { s, next } = make();
    expect([await next("p0", 0), await next("p0", 2), await next("p0", 10), await next("p3", 2)]).toEqual(["p0 xa", "p0 xb", "p3 xc", "p0 xa"]);
    s.ignore({ text: "xc", language: "en", start: 0, end: 2 });
    s.ignore({ text: "xa", language: "en", start: 0, end: 2 });
    expect([await next("p0", 10), await next("p1", 0)]).toEqual(["p0 xb", "p0 xb"]);
    s.ignore({ text: "xb", language: "en", start: 0, end: 2 });
    expect(await next("p0", 0)).toBeNull();
  });

  it("says so if the words can't be checked, and asks again the next time", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    let down = true;
    const { next } = make((words) => (down ? Promise.reject(new Error("down")) : words.filter((w) => w.startsWith("x"))));
    await expect(next("p0", 0)).rejects.toThrow("down");
    down = false;
    expect(await next("p0", 0)).toBe("p0 xa");
    warn.mockRestore();
  });

  it("stops when the source changes meanwhile", async () => {
    const { s, next } = make(() => new Promise((done) => setTimeout(() => done([]), 5)));
    const found = next("p0", 0);
    s.setOptions(null);
    expect(await found).toBeUndefined();
  });
});
