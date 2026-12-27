// A reviewed document that is opened and saved, again and again, has the same changes each time.
import "../../layout/test-canvas-setup";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, footerPartXml, headerPartXml, makeDocx, REL_TYPES, relsXml, stylesPartXml } from "../../import/docx/fixture";
import { rounds } from "./rounds";
import { box, by, CASES, del, ins, MARK_DEL, MARK_INS, p, r, row, table } from "./word";

const looks = { Plain: "", Title: `<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr>`, Item: `<w:pPr><w:ind w:left="720"/></w:pPr>`, Note: `<w:pPr><w:spacing w:before="200"/></w:pPr><w:rPr><w:i/></w:rPr>` };
const names = Object.keys(looks);
const styles = stylesPartXml(Object.entries(looks).map(([id, look]) => `<w:style w:type="paragraph"${id === "Plain" ? ' w:default="1"' : ""} w:styleId="${id}"><w:name w:val="${id}"/>${look}</w:style>`).join(""));
const styled = (name: string): string => `<w:pStyle w:val="${name}"/>`;
const mark = (id: number, name: string, inner: string): string => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

interface More { header?: string; footer?: string; note?: string; comments?: string }
function file(body: string, { header = "", footer = "", note = "", comments = "" }: More = {}): Uint8Array {
  const bands = `<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/></w:sectPr>`;
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body + bands).replace("<w:document ", `<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `),
    "word/styles.xml": styles, "word/header1.xml": headerPartXml(p(header)), "word/footer1.xml": footerPartXml(p(footer)),
    "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${p(note)}</w:footnote></w:footnotes>`,
    "word/comments.xml": `<w:comments ${NS}>${comments}</w:comments>`,
    "word/_rels/document.xml.rels": relsXml([
      { id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }, { id: "rId2", type: REL_TYPES.header, target: "header1.xml" }, { id: "rId3", type: REL_TYPES.footer, target: "footer1.xml" },
      { id: "rId4", type: REL_TYPES.header.replace(/header$/, "footnotes"), target: "footnotes.xml" }, { id: "rId5", type: REL_TYPES.header.replace(/header$/, "comments"), target: "comments.xml" },
    ]),
  });
}
const NOTE = `<w:r><w:footnoteReference w:id="2"/></w:r>`;

async function same(bytes: Uint8Array): Promise<Record<string, string[]>> {
  const [first, ...later] = await rounds(bytes);
  for (const [i, x] of later.entries()) expect({ round: i + 1, ...x.content }).toEqual({ round: i + 1, ...first!.content });
  expect(first!.warnings.filter((w) => w.includes("lost"))).toEqual([]);
  return first!.content;
}

describe("a reviewed document, opened and saved again and again", () => {
  it("has all of its changes when headers and notes have bookmarks numbered on from those of the body", async () => {
    // The first numbers after the highest in the body used to be those of our own marks.
    const at = (id: number, name: string): string => mark(id, name, r(name));
    const { text, bookmarks } = await same(file(
      p(mark(7, "body", r("Dogs")) + r(", cats") + del("; and") + ins(".")) + p(r("More ") + del("old") + ins("new") + r(" text") + NOTE),
      { header: at(8, "header"), footer: at(9, "footer"), note: at(10, "note") },
    ));
    expect(text!.map((x) => x.replace(/ \d+$/, ""))).toEqual(['delete "; and" Ada', 'delete "old" Ada', 'insert "." Ada', 'insert "new" Ada']);
    expect(bookmarks).toHaveLength(4);
    expect(bookmarks).toContain("body: Dogs");
  });

  it("keeps bookmarks that have the same number", async () => {
    const { bookmarks } = await same(file(p(mark(0, "one", r("One")) + r(" and ") + mark(0, "two", r("two")) + ins("!")), { header: mark(0, "three", r("x")) }));
    expect(bookmarks!.filter((b) => !b.startsWith("three"))).toEqual(["one: One", "two: two"]);
    expect(bookmarks).toHaveLength(3);
  });

  const [gone, came] = [(s: string, style: string): string => p(del(s), MARK_DEL, styled(style)), (s: string, style: string): string => p(ins(s), MARK_INS, styled(style))];
  it.each([
    ["removed", gone("old", "Item"), ["Plain|first", "Note|last"], ["Plain|first", "Item|old", "Note|last"]],
    ["added", came("new", "Item"), ["Plain|first", "Item|new", "Note|last"], ["Plain|first", "Note|last"]],
    ["replaced", gone("old", "Item") + came("new", "Title"), ["Plain|first", "Title|*new*", "Note|last"], ["Plain|first", "Item|old", "Note|last"]],
    ["replaced the other way round", came("new", "Title") + gone("old", "Item"), ["Plain|first", "Title|*new*", "Note|last"], ["Plain|first", "Item|old", "Note|last"]],
  ])("has the style of each paragraph beside one that was %s", async (_what, changed, accepted, rejected) => {
    const content = await same(file(p(r("first"), "", styled("Plain")) + changed + p(r("last"), "", styled("Note"))));
    expect([content.accepted, content.rejected]).toEqual([accepted, rejected]);
  });

  it.each([["in the line", true], ["beside the text", false]])("has what stands behind a text box %s", async (_what, inLine) => {
    const comments = `<w:comment w:id="5" w:author="Bob" w:date="2026-03-02T10:00:00Z" w:initials="B">${p(r("Why?"))}</w:comment>`;
    const inner = `<w:bookmarkStart w:id="4" w:name="inner"/>` + p(mark(1, "word", r("in it"))) + `<w:bookmarkEnd w:id="4"/>`;
    const content = await same(file(p(`<w:commentRangeStart w:id="5"/>` + box(inner, inLine) + r("b ") + ins("new ") + `<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>` + del("old") + mark(6, "late", r("late"))) + p(r("z")), { comments }));
    expect(content.text!.map((x) => x.replace(/ \d+$/, ""))).toEqual(['delete "old" Ada', 'insert "new " Ada']);
    expect(content.bookmarks).toContain("late: late");
    expect(content.bookmarks!.map((b) => b.split(":")[0])).toEqual(["inner", "late", "word"]);
    expect(content.comments![0]).toMatch(/b new : Bob open$/);
  });

  it("has a bookmark that ends behind the last paragraph", async () => {
    const { bookmarks } = await same(file(p(r("One")) + `<w:bookmarkStart w:id="3" w:name="all"/>` + p(r("two")) + `<w:bookmarkEnd w:id="3"/>`));
    expect(bookmarks).toEqual(["all: two"]);
  });

  it("has bookmarks and comments in what was removed", async () => {
    const comments = `<w:comment w:id="5" w:author="Bob" w:date="2026-03-02T10:00:00Z" w:initials="B">${p(r("Why?"))}</w:comment>`;
    const about = `<w:commentRangeStart w:id="5"/>${del("chapter")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>`;
    const content = await same(file(p(r("first")) + p(del("a")) + p(mark(3, "chapter", del("Old ") + about), MARK_DEL, styled("Title")) + p(r("last"), "", styled("Note")), { comments }));
    expect([content.bookmarks, content.comments]).toEqual([["chapter: Old chapter"], ["chapter: Bob open"]]);
  });

  it.each(Object.entries(CASES))("has the same changes: %s", async (_what, body) => {
    await same(file(body));
  });

  it("has the same changes, whatever they are", async () => {
    let seed = 1;
    const dice = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const pick = <T>(all: readonly T[]): T => all[dice(all.length)]!;
    const who = (): string => pick(["Ada Lovelace", "Bob", "Cy Young"]);
    const when = (): string => `2026-03-0${1 + dice(8)}T10:00:00Z`;
    const mine = (tag: "ins" | "del", inner: string, a: string, d: string): string => `<w:${tag} ${by(a, d)}>${tag === "del" ? inner.replace(/<w:t(?=[ >])/g, "<w:delText").replace(/<\/w:t>/g, "</w:delText>") : inner}</w:${tag}>`;
    for (let round = 0; round < 60; round++) {
      const inLine = dice(2) === 0;
      let words = 0;
      let marks = 0;
      const look = (): string => pick(["", "", "", "<w:b/>", "<w:i/>"]);
      const text = (rPr = look()): string => r(`${pick(["red", "blue", "green"])}${words++} `, rPr);
      const changedLook = (): string => r(`look${words++} `, `<w:b/><w:rPrChange ${by(who(), when())}><w:rPr>${pick(["", "<w:i/>"])}</w:rPr></w:rPrChange>`);
      const piece = (): string => pick([text, text, () => box(p(text()), inLine), () => box(p(text() + box(p(text()), inLine) + text()), inLine), () => mine("ins", text(), who(), when()), () => mine("del", text(), who(), when()), changedLook, () => mark(marks++, `m${marks}`, text())])();
      const line = (): string => Array.from({ length: 1 + dice(4) }, piece).join("");
      const paragraph = (): string => {
        const [a, d, style] = [who(), when(), styled(pick(names))];
        return pick([
          () => p(line(), "", style), () => p(line(), "", style),
          () => p(mine("ins", text(""), a, d), `<w:ins ${by(a, d)}/>`, style), () => p(mine("del", text(""), a, d), `<w:del ${by(a, d)}/>`, style),
          () => p(line(), `<w:ins ${by(a, d)}/>`, style), () => p(line(), `<w:del ${by(a, d)}/>`, style),
        ])();
      };
      const rows = (): string => table(row([text(), line()]), ...Array.from({ length: 1 + dice(2) }, () => pick([() => row([line(), text()]), () => row([mine("ins", text(""), "Bob", when()), mine("ins", text(""), "Bob", when())], `<w:ins ${by("Bob")}/>`), () => row([mine("del", text(""), "Bob", when()), mine("del", text(""), "Bob", when())], `<w:del ${by("Bob")}/>`)])())) + p(text());
      const body = p(text()) + Array.from({ length: 3 + dice(5) }, () => (dice(6) === 0 ? rows() : paragraph())).join("") + p(text());
      const content = await rounds(file(body, { header: mark(marks, "header", r("h")), footer: mark(marks + 1, "footer", r("f")) }));
      for (const [i, x] of content.slice(1).entries()) expect({ round, saved: i + 1, body, ...x.content }).toEqual({ round, saved: i + 1, body, ...content[0]!.content });
    }
  }, 120_000);
});
