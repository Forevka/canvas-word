import { describe, expect, it } from "vitest";
import { initials } from "./names";
import { enDash, sentenceCase, shortestRange, shortRange, titleCase } from "./text";

describe("page ranges", () => {
  it("are written with an en dash", () => {
    expect(enDash("12-15")).toBe("12–15");
    expect(enDash("12--15, 20 - 21")).toBe("12–15, 20–21");
    expect(enDash("xii-xv")).toBe("xii–xv");
  });
  it("are shortened as Chicago does", () => {
    for (const [full, short] of [["3-10", "3–10"], ["71-72", "71–72"], ["100-104", "100–104"], ["101-108", "101–8"], ["321-328", "321–28"], ["498-532", "498–532"], ["1087-1089", "1087–89"], ["1103-1113", "1103–13"], ["600-613", "600–613"]]) {
      expect(shortRange(full!, "chicago")).toBe(short);
    }
  });
  it("are shortened as MLA and Vancouver do", () => {
    expect(shortRange("103-104", "mla")).toBe("103–04");
    expect(shortRange("96-101", "mla")).toBe("96–101");
    expect(shortRange("193-200", "mla")).toBe("193–200");
    expect(shortestRange("284-287")).toBe("284-7");
    expect(shortestRange("93-113")).toBe("93-113");
  });
});

describe("capitals", () => {
  it("make a headline of an English title only", () => {
    expect(titleCase("the origin of species by means of natural selection")).toBe("The Origin of Species by Means of Natural Selection");
    expect(titleCase("what sleep is for: a self-report study of mRNA")).toBe("What Sleep Is For: A Self-Report Study of mRNA");
    expect(titleCase("Die Leiden des jungen Werthers", "de")).toBe("Die Leiden des jungen Werthers");
    expect(titleCase("la vie et la mort", undefined, "fr-FR")).toBe("la vie et la mort");
    expect(titleCase("мова і мислення")).toBe("мова і мислення");
    expect(titleCase("sleep and memory", undefined, "uk-UA")).toBe("Sleep and Memory");
  });
  it("become a sentence, but for acronyms and names that are marked", () => {
    expect(sentenceCase("The Use of DNA in the Study of Sleep: A Review", new Set())).toBe("The use of DNA in the study of sleep: A review");
    expect(sentenceCase("A History of France", new Set(["France"]))).toBe("A history of France");
  });
});

describe("initials", () => {
  const spaced = { dot: ".", gap: " ", hyphen: "-" };
  it("come from names, and from initials", () => {
    expect(initials("John Maynard", spaced)).toBe("J. M.");
    expect(initials("J.M.", spaced)).toBe("J. M.");
    expect(initials("JM", spaced)).toBe("J. M.");
    expect(initials("Jean-Paul", spaced)).toBe("J.-P.");
    expect(initials("Іван Якович", spaced)).toBe("І. Я.");
    expect(initials("Ludwig van", spaced)).toBe("L. van");
    expect(initials(undefined, spaced)).toBe("");
  });
});
