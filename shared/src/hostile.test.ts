// Text from files, the clipboard and other people that is made to take long. Each of these
// took many seconds, or never ended, when time grew faster than the text.
import { describe, expect, it } from "vitest";
import { compareDocuments } from "./compare";
import { parseFieldInstruction, splitMergeFields } from "./fields";
import { formatMergeValue } from "./mailMerge/fill";
import { letterNames } from "./mailMerge/fileNames";
import { parseDelimited, toRecipients } from "./mailMerge/recipients";
import { blankDocument } from "./model/blank";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import type { Document, Paragraph, Run } from "./model/document";
import { joinLines } from "./model/text";

/** What it gives, if that takes no more than three seconds. */
const quick = <T>(f: () => T): T => {
  const start = performance.now();
  const out = f();
  expect(performance.now() - start).toBeLessThan(3000);
  return out;
};
const times = <T>(n: number, f: (i: number) => T): T[] => Array.from({ length: n }, (_, i) => f(i));

describe("the instruction of a field", () => {
  const args = (s: string): string[] => parseFieldInstruction(s).args;

  it("has merge fields inside, with quotation marks of their own", () => {
    expect(args(' IF { MERGEFIELD "First name" } = "" "Hello" "Dear {MERGEFIELD "First name"}!" ')).toEqual(['{ MERGEFIELD "First name" }', "=", "", "Hello", 'Dear {MERGEFIELD "First name"}!']);
    expect(args(' IF a="b c" "{x" "" ')).toEqual(['a="b', 'c"', "{x", ""]);
    expect(splitMergeFields('"Dear { mergefield  a b } and {PAGE} {MERGEFIELD c}')).toEqual(['"Dear ', "mergefield  a b", " and {PAGE} ", "MERGEFIELD c", ""]);
    expect(splitMergeFields("{ { MERGEFIELD a }")).toEqual(["{ ", "MERGEFIELD a", ""]);
  });

  it("may leave a quotation mark or a brace open", () => {
    expect(args(' IF a = "b {MERGEFIELD c} d')).toEqual(["a", "=", '"b', "{MERGEFIELD c}", "d"]);
    expect(args(' IF a "b" "')).toEqual(["a", "b", '"']);
    expect(args(" IF {MERGEFIELD a")).toEqual(["{MERGEFIELD", "a"]);
  });

  it.each([
    ["an open quotation mark, then merge fields", ' IF "' + "{MERGEFIELD a}".repeat(27), 28],
    ["the same, with a lot of them", ' IF "' + "{MERGEFIELD a}".repeat(20_000), 20_001],
    ["merge fields with open quotation marks", " IF " + 'a{MERGEFIELD "x }'.repeat(20_000), undefined],
    ["open braces", " IF " + "{ MERGEFIELD a".repeat(50_000), undefined],
    ["blanks after an open brace", " IF {MERGEFIELD" + " ".repeat(300_000), 1],
  ])("is read in time with %s", (_, text, count) => {
    const found = quick(() => (splitMergeFields(text), args(text)));
    if (count !== undefined) expect(found).toHaveLength(count);
  });
});

describe("mail merge", () => {
  const shown = (picture: string): string => formatMergeValue({ name: "MERGEFIELD", args: ["a", "\\#", picture], raw: "" }, "1234.5");

  it("takes any picture of a number", () => {
    expect(shown("$#,##0.00 net")).toBe("$1,234.50 net");
    quick(() => shown(",".repeat(200_000) + "x"));
    expect(shown("0." + "0".repeat(200))).toMatch(/^1234\.50+$/);
  });

  it("tells columns with the same long name apart", () => {
    const long = "Delivery address line ".repeat(3).trim();
    const { fields } = quick(() => toRecipients([[long, long, long], ["a", "b", "c"]]));
    expect(new Set(fields).size).toBe(3);
  });

  it("takes as many columns as Word, and any number of rows", () => {
    const wide = quick(() => toRecipients(parseDelimited("a,".repeat(10_000) + "\n" + "b\n".repeat(10_000))));
    expect([wide.fields.length, wide.rows.length, wide.rows[0]!.length]).toEqual([255, 10_000, 255]);
    expect(quick(() => toRecipients(parseDelimited("a,b\n" + "x,y\n".repeat(200_000)))).rows).toHaveLength(200_000);
  });

  it("numbers letters that have the same name", () => {
    const names = quick(() => letterNames("Letter", ["a"], times(20_000, () => ["x"]), "docx"));
    expect(new Set(names).size).toBe(20_000);
  });
});

it("joins lines, whatever blanks are in them", () => {
  expect(joinLines("a \n b  c\n\n\td\n", " ")).toBe("a b  c d ");
  quick(() => joinLines(" ".repeat(500_000) + "a", " "));
});

describe("comparing", () => {
  const run = (text: string, bold = false): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, bold } });
  const p = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: DEFAULT_PARA_STYLE });
  const doc = (blocks: Paragraph[]): Document => ({ ...blankDocument(), blocks });
  const words = times(20_000, (i) => `w${i}`);

  it.each<[string, () => [Paragraph[], Paragraph[]]]>([
    ["a paragraph where every second word changed", () => {
      const version = (k: string): Paragraph[] => [p(k, run(times(40_000, (i) => (i % 2 ? `u${i}` : `${k}longer${i}`)).join(" ")))];
      return [version("a"), version("b")];
    }],
    ["a paragraph where each word looks different", () => {
      const version = (k: string): Paragraph[] => [p(k, ...times(20_000, (i) => run(`${i % 9 ? "u" : k}${i} `, i % 2 === 0)))];
      return [version("a"), version("b")];
    }],
    ["a paragraph that was divided into thousands", () => [
      [p("a", run(words.join(" ")))],
      [p("b", run(words.slice(0, 10_000).join(" "))), ...times(5000, (i) => p(`b${i}`, run(words.slice(10_000 + i * 2, 10_002 + i * 2).join(" "))))],
    ]],
    ["paragraphs of thousands of words", () => {
      const version = (k: string, step: number): Paragraph[] => times(200, (i) => p(k + i, run(times(3000, (j) => `w${(i * 31 + j * step) % 20_000}`).join(" "))));
      return [version("a", 1), version("b", 2)];
    }],
  ])("ends in time with %s", (_, versions) => {
    const [a, b] = versions();
    const found = quick(() => compareDocuments(doc(a), doc(b)));
    expect(found.changes.length).toBeGreaterThan(0);
  });
});
