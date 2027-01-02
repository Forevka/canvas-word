import { describe, expect, it } from "vitest";
import { blankDocument } from "./model/blank";
import { DEFAULT_CHAR_STYLE } from "./model/defaults";
import { buildTocInstruction, buildTocParagraphs, headingLevels, parseTocInstruction, type TocSwitches } from "./toc";

describe("TOC switches ⇄ instruction round-trip", () => {
  const cases: { name: string; sw: TocSwitches }[] = [
    { name: "level range + hyperlinks + web-hide", sw: { outlineRange: { from: 1, to: 3 }, useOutlineLevels: false, hyperlinks: true, hideInWeb: true } },
    { name: "wide range, outline levels", sw: { outlineRange: { from: 1, to: 5 }, useOutlineLevels: true, hyperlinks: false, hideInWeb: false } },
    { name: "separator + hide-numbers range", sw: { outlineRange: { from: 1, to: 2 }, useOutlineLevels: false, hyperlinks: true, hideInWeb: false, separator: "—", hidePageNumberRange: { from: 3, to: 4 } } },
    { name: "no range (flags only)", sw: { useOutlineLevels: true, hyperlinks: true, hideInWeb: false } },
  ];

  for (const c of cases) {
    it(`re-parses to the same switches: ${c.name}`, () => {
      expect(parseTocInstruction(buildTocInstruction(c.sw))).toEqual(c.sw);
    });
  }

  it("builds a Word-shaped instruction string", () => {
    expect(buildTocInstruction({ outlineRange: { from: 1, to: 3 }, useOutlineLevels: false, hyperlinks: true, hideInWeb: true }))
      .toBe(' TOC \\o "1-3" \\h \\z ');
  });
});

describe("headingLevels", () => {
  it("goes by the names of headings, not by names that end like one", () => {
    const styles = [["a", "heading 2"], ["b", "Table heading 1"], ["c", "Clause", "a"], ["d", "Row", "b"]].map(([id, name, basedOn]) => ({ id: id!, name: name!, char: {}, para: {}, ...(basedOn ? { basedOn } : {}) }));
    const level = headingLevels({ ...blankDocument(), stylesheet: { styles, defaultStyleId: "a" } });
    expect(["a", "b", "c", "d"].map(level)).toEqual([2, null, 2, null]);
  });
});

describe("the title of the contents", () => {
  const titled = (heading: string, opts = {}) => {
    const doc = blankDocument();
    const p = doc.blocks[0]!;
    if (p.kind !== "paragraph") throw new Error("a blank document begins with a paragraph");
    const style = p.runs[0]?.style ?? DEFAULT_CHAR_STYLE;
    return buildTocParagraphs({ ...doc, blocks: [{ ...p, runs: [{ text: heading, style }], style: { ...p.style, outlineLevel: 1 } }] }, opts).map((e) => e.runs[0]!.text);
  };

  it("is in the document's language", () => {
    expect(titled("Мости України і їхня історія")).toEqual(["Зміст", "Мости України і їхня історія"]);
    expect(titled("Bridges")).toEqual(["Table of Contents", "Bridges"]);
    expect(titled("Мосты и объекты")).toEqual(["Table of Contents", "Мосты и объекты"]);
  });

  it("is what the caller says", () => {
    expect(titled("Мости України і їхня історія", { title: { text: "Розділи" } })[0]).toBe("Розділи");
    expect(titled("Мости України і їхня історія", { title: null })).toEqual(["Мости України і їхня історія"]);
  });
});
