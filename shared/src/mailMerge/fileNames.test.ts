import { expect, it } from "vitest";
import { letterNames, suggestedNamePattern } from "./fileNames";

const names = (pattern: string, ...companies: string[]): string[] => letterNames(pattern, ["Company", "First Name"], companies.map((c, i) => [c, `N${i}`]), "docx");

it("names letters by a pattern, each once", () => {
  expect(names("Offer {company} {First_Name}", "Fjord", "Mill")).toEqual(["Offer Fjord N0.docx", "Offer Mill N1.docx"]);
  expect(names("{Company}", "Fjord", "fjord", "Fjord (2)")).toEqual(["Fjord.docx", "fjord (2).docx", "Fjord (2) (2).docx"]);
  expect(names("{Town}", "x")).toEqual(["{Town}.docx"]);
});

it("makes names that every system takes", () => {
  expect(names("{Company}", "../../etc", 'a/b\\c:"d"', "", "NUL", "x. ", "one\ntwo", "ä".repeat(300)).map((n) => n.replace(/ä+/, (x) => `${x.length}`))).toEqual([
    "etc.docx", "a b c d.docx", "Letter 3.docx", "NUL_.docx", "x.docx", "one two.docx", "120.docx",
  ]);
});

it("offers the first column that differs in every row, else the name alone", () => {
  const rows = [["Ms", "Ash"], ["Mr", "Birch"], ["Ms", "Cole"]];
  expect(suggestedNamePattern("Letter", ["Title", "Last name"], rows)).toBe("Letter {Last name}");
  expect(suggestedNamePattern("Letter", ["Title"], [["Ms"], ["ms "], [""]])).toBe("Letter");
});
