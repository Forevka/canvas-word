import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { CORPUS } from "./corpus";
import { percent, score } from "./score";

const file = (start: string): Uint8Array => CORPUS[Object.keys(CORPUS).find((k) => k.startsWith(start))!]!();
const change = (bytes: Uint8Array, part: string, from: string, to: string): Uint8Array => {
  const files = unzipSync(bytes);
  const xml = strFromU8(files[part]!);
  expect(xml).toContain(from);
  return zipSync({ ...files, [part]: strToU8(xml.replace(from, to)) });
};

describe("the score", () => {
  it("is full for the same file, and notices words, a chart's numbers and custom XML that changed", () => {
    const figures = file("figures");
    expect(percent(score(figures, figures))).toBe(100);
    for (const [bytes, part, from, to] of [
      [figures, "word/document.xml", "Sales by year", "Costs by year"],
      [figures, "word/charts/chart1.xml", "</c:v>", "9</c:v>"],
      [file("form"), "customXml/item1.xml", "</", " changed</"],
    ] as const) expect(percent(score(bytes, change(bytes, part, from, to))), part).toBeLessThan(100);
  });
  it("doesn't mind how text is divided, or that there is none", () => {
    const f = file("figures");
    expect(percent(score(f, change(f, "word/document.xml", "Sales by year</w:t>", 'Sal</w:t><w:t>es by year</w:t>')))).toBe(100);
    const empty = change(f, "word/document.xml", "Sales by year", " ");
    expect(percent(score(empty, empty))).toBe(100);
  });
});
