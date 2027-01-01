import { describe, expect, it } from "vitest";
import { byAlphabet } from "./alphabet";
import { createCitationFormatter } from "./format";
import { plain } from "./text";
import type { CitationStyleId, Source } from "./types";

let n = 0;
/** "Коваль, Олена; Бойко, П." or nobody. */
const src = (author: string, title = "Про річки", year: string | undefined = "2020", more: Partial<Source> = {}): Source => ({
  tag: `s${++n}`, type: "book", title, ...(year ? { year } : {}),
  ...(author ? { author: author.split(";").map((p) => { const [family, given] = p.trim().split(", "); return { family: family!, ...(given ? { given } : {}) }; }) } : {}), ...more,
});
const shuffled = <T>(list: readonly T[]): T[] => list.map((x, i) => [x, (i * 7919 + 13) % 31] as const).sort((a, b) => a[1] - b[1] || 1).map(([x]) => x).reverse();
const names = (list: readonly Source[], style: CitationStyleId = "ieee"): string[] => byAlphabet(shuffled(list), style).map((s) => s.author?.[0]?.family ?? s.author?.[0]?.literal ?? s.title!);
/** `list` is in its right order. */
const expectOrder = (list: readonly Source[], style: CitationStyleId = "ieee"): void => {
  expect(byAlphabet(shuffled(list), style).map((s) => s.tag)).toEqual(list.map((s) => s.tag));
  expect(byAlphabet([...list].reverse(), style).map((s) => s.tag)).toEqual(list.map((s) => s.tag));
};

describe("the Ukrainian alphabet", () => {
  it("has each letter in its place", () => {
    expectOrder([..."абвгґдеєжзиіїйклмнопрстуфхцчшщьюя"].map((ch) => src(`О${ch}ко, А.`)));
  });
  it("sorts names as a Ukrainian reader looks for them", () => {
    const right = ["Гайда", "Гнатюк", "Гущак", "Ґалаґан", "Ґудзь", "Дорошенко", "Ельський", "Енко", "Євтушенко", "Єнко", "Жук", "Зима", "Зінько", "Зякун", "Ивасик", "Іваненко", "Їжак", "Йосипенко", "Квітка", "Щука", "Юрко", "Ярема"];
    expect(names(right.map((f) => src(`${f}, О.`)))).toEqual(right);
  });
  it("doesn't count the apostrophe, whichever it is, nor the mark of a stress", () => {
    const right = ["Вяз", "В'язенко", "В’язовська", "Вʼялий", "Вя\u0301ткін"];
    expect(names(right.map((f) => src(`${f}, О.`)))).toEqual(right);
  });
  it("takes letters made of two signs, capitals and a Latin I for what they look like", () => {
    const right = ["Зима", "ІВАНЕНКО", "Iванчук", "І\u0308жак", "И\u0306осипенко", "Квітка"];
    expect(names(right.map((f) => src(`${f}, О.`)))).toEqual(right);
  });
  it("has the whole name before a longer one, and both before the first of two", () => {
    expectOrder([src("Коваль, Я."), src("Коваль-Бойко, А."), src("Ковальчук, А."), src("Нечуй-Левицький, І."), src("Нечуйко, А.")]);
  });
});

describe("the languages", () => {
  it("come as Ukrainian, other Cyrillic, Latin, the rest", () => {
    expectOrder([
      src("Щербак, І.", "Історія міста"), src("Яковенко, Н.", "Нарис"), src("Абрамов, С.", "История вопроса", "2001", { language: "ru" }), src("Быков, В.", "Мёртвым не больно"),
      src("Димитров, П.", "Реките и градовете", "2001", { language: "bg" }), src("Adams, J.", "Rivers"), src("Žukauskas, A.", "Upės"), src("", "1984"), src("Ωνάσης, Α.", "Ποτάμια"),
    ]);
  });
  it("are told by the letters where the source doesn't say, or says what Word was set to", () => {
    expectOrder([src("Яценко, О.", "Основи права", "2001", { language: "en-US" }), src("Азаров, Н.", "Теория права и государства"), src("Азаров, Н.", "Издание второе", "2021")]);
  });
  it("don't count where a title begins with a number or a quotation mark", () => {
    expectOrder([src("", "100 років потому"), src("", "«Кобзар» у школі"), src("", "Мости"), src("", "2 rivers"), src("", "10 rivers"), src("", "The bridge"), src("", "A city")]);
  });
  it("are told by the title before the journal, and not by what it quotes", () => {
    expectOrder([
      src("Бойко, А.", "Образ Раскольникова в романі «Преступление и наказание»"), src("Гай, О.", "Поезія Тичини", "2001", { containerTitle: "Вопросы литературы" }), src("Яр, О.", "Мова"),
      src("Агеев, О.", "Роман", "2001", { containerTitle: "Вопросы литературы" }), src("Бунин, О.", "О романе «Тіні забутих предків» и его авторе"),
    ]);
  });
  it("are known however a list of sources writes them", () => {
    for (const language of ["ru", "ru-RU", "ru_RU", "rus", "Russian"]) expectOrder([src("Яр, О.", "Закон"), src("Агеев, О.", "Закон", "2001", { language })]);
    for (const language of ["uk", "uk_UA", "ukr", "Ukrainian"]) expectOrder([src("Яр, О.", "Слово и дело", "2001", { language }), src("Smith, J.")]);
  });
  it("count for a title that only begins with Latin letters", () => {
    expectOrder([src("", "Ярмарок"), src("", "COVID-19 в Україні"), src("", "XX століття в історії України"), src("", "ABC"), src("", "Zoo в словах"), src("Xylo, A.", "Річки України", "2001", { language: "uk" })].slice(0, 4));
    expectOrder([src("", "Ярмарок"), src("Xylo, A.", "Річки України", "2001", { language: "uk" })]);
  });
  it("sorts Latin letters without their marks", () => {
    expectOrder([src("Łukasz, A."), src("Lund, A."), src("Müller, A."), src("Mullins, A."), src("Øberg, A."), src("O'Brien, A."), src("Ofner, A."), src("Zola, É.")]);
  });
});

describe("one author", () => {
  it("is sorted by year, then by title, however the name is signed", () => {
    expectOrder([
      src("Коваль, О.", "Без дати", ""), src("Коваль, Олена", "Ярмарок", "1999"), src("Коваль, О.", "Газета", "2004"), src("Коваль, Олена", "Ґанок", "2004"), src("Коваль, О.", "Дім", "2004"),
      src("Коваль, О.; Бойко, П.", "Абетка", "1990"), src("Коваль, О. П.", "Абетка", "1990"),
    ]);
  });
  it("gives way to the title where nobody is named", () => {
    expectOrder([src("Бойко, А.", "Яблуко"), src("", "Вода"), src("Гай, А.", "Абрикос")]);
  });
});

describe("ДСТУ", () => {
  it("goes by what an entry begins with: of four authors that is the title, of a standard its number", () => {
    expectOrder([
      src("Бойко, А.", "Яблуко"), src("Яременко, А.; Б, Б.; В, В.; Г, Г.", "Вода"), src("", "Бібліографічне посилання", "2016", { type: "standard", number: "ДСТУ 8302:2015" }),
      src("", "Економіка", "2016", { editor: [{ family: "Абрамчук", given: "А." }] }), src("Жук, А."),
    ], "dstu");
    expectOrder([src("Бойко, А."), src("Яременко, А.; Б, Б.; В, В.; Г, Г.", "Вода")], "ieee");
  });
});

describe("a numbered style by the alphabet", () => {
  const [latin, last, first, never] = [src("Smith, J.", "Rivers"), src("Ґудзь, О."), src("Гущак, О."), src("Дорошенко, О.")];
  const sources = Object.fromEntries([latin, last, first, never].map((s) => [s.tag, s]));
  const cited = [latin.tag, last.tag, first.tag];
  it.each(["ieee", "vancouver", "dstu"] as const)("numbers from 1, in the text too: %s", (style) => {
    const f = createCitationFormatter(sources, { style, cited, order: "alphabet" });
    expect(f.bibliography().map((e) => e.tag)).toEqual([first.tag, last.tag, latin.tag]);
    expect(plain(f.citation([{ tag: latin.tag }]))).toMatch(/^[[(]3[\])]$/);
    const all = createCitationFormatter(sources, { style, cited, all: true, order: "alphabet" });
    expect(all.bibliography().map((e) => e.tag)).toEqual([first.tag, last.tag, never.tag, latin.tag]);
  });
  it("is only for those who ask, and changes nothing in a style that names the author", () => {
    expect(createCitationFormatter(sources, { style: "ieee", cited }).bibliography().map((e) => e.tag)).toEqual(cited);
    const named = (order: "cited" | "alphabet"): unknown => createCitationFormatter(sources, { style: "apa", cited, order }).bibliography();
    expect(named("alphabet")).toEqual(named("cited"));
  });
});
