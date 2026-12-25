// Test helper: what Word makes of a reviewed document, worked out on the XML itself and
// without any of our code, so that it can be compared with what the editor makes of it.
import { child, elsOf, find, parsePart, type XmlEl } from "./xml";

/** The text of each paragraph after accepting or rejecting everything. */
export function wordText(documentXml: string, how: "accept" | "reject"): string[] {
  const gone = how === "accept" ? ["w:del", "w:moveFrom"] : ["w:ins", "w:moveTo"];
  const text = (n: XmlEl): string => elsOf(n).map((c) => {
    if (gone.includes(c.tagName) || c.tagName === "w:pPr") return "";
    if (c.tagName === "w:t" || c.tagName === "w:delText") return c.children.join("");
    if (c.tagName === "w:tab") return "\t";
    if (c.tagName === "w:br" || c.tagName === "w:cr") return "\n";
    return text(c);
  }).join("");
  const story = (n: XmlEl): string[] => {
    const out: string[] = [];
    let open = "";
    const flush = (): void => { if (open) out.push(open); open = ""; };
    for (const c of elsOf(n)) {
      if (c.tagName === "w:p") {
        open += text(c);
        const mark = child(child(c, "w:pPr"), "w:rPr");
        if (gone.some((t) => child(mark, t))) continue; // its end is gone: the next one goes on
        out.push(open);
        open = "";
      } else if (c.tagName === "w:tbl") {
        flush();
        for (const tr of elsOf(c).filter((r) => r.tagName === "w:tr")) {
          if (gone.some((t) => child(child(tr, "w:trPr"), t))) continue;
          for (const tc of elsOf(tr).filter((x) => x.tagName === "w:tc")) out.push(...story(tc));
        }
      } else if (c.tagName === "w:sdt" || c.tagName === "w:sdtContent") out.push(...story(c));
    }
    flush();
    return out;
  };
  // A line break is a paragraph of its own in the editor.
  return story(find(parsePart(documentXml, "document.xml"), "w:body")!).flatMap((p) => p.split("\n"));
}

// ---- reviewed documents, as Word writes them ----

export const by = (who = "Ada Lovelace", date = "2026-03-01T10:00:00Z"): string => `w:id="1" w:author="${who}" w:date="${date}"`;
export const r = (text: string, rPr = ""): string => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const ins = (text: string, who?: string, date?: string): string => `<w:ins ${by(who, date)}>${r(text)}</w:ins>`;
export const del = (text: string, who?: string, date?: string): string => `<w:del ${by(who, date)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
export const p = (content: string, mark = "", pPr = ""): string => `<w:p>${mark || pPr ? `<w:pPr>${pPr}${mark ? `<w:rPr>${mark}</w:rPr>` : ""}</w:pPr>` : ""}${content}</w:p>`;
export const MARK_INS = `<w:ins ${by()}/>`;
export const MARK_DEL = `<w:del ${by()}/>`;
export const row = (cells: string[], trPr = ""): string => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ""}${cells.map((c) => `<w:tc><w:p>${c}</w:p></w:tc>`).join("")}</w:tr>`;
export const table = (...rows: string[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join("")}</w:tbl>`;


export const CASES: Record<string, string> = {
  "words in a sentence": p(r("The ") + del("old ") + ins("new ") + r("text.")),
  "a change by somebody in a change by somebody else": p(r("a ") + `<w:ins ${by()}>${r("one ")}${del("two ", "Bob")}${r("three")}</w:ins>`),
  "a new paragraph in the middle": p(r("First")) + p(ins("Second"), MARK_INS) + p(r("Third")),
  "a paragraph divided in two": p(r("Left"), MARK_INS) + p(r("right")),
  "several new paragraphs": p(r("a"), MARK_INS) + p(ins("b"), MARK_INS) + p(ins("c"), MARK_INS) + p(r("d")),
  "a removed paragraph": p(r("First")) + p(del("Second"), MARK_DEL) + p(r("Third")),
  "several removed paragraphs": p(r("a")) + p(del("b"), MARK_DEL) + p(del("c"), MARK_DEL) + p(del("d"), MARK_DEL) + p(r("e")),
  "two paragraphs joined": p(r("Left "), MARK_DEL) + p(r("right")),
  "text replaced across paragraphs": p(r("Keep ") + del("this and"), MARK_DEL) + p(del("that ") + ins("only ") + r("this")),
  "additions and removals side by side": p(r("a"), MARK_INS) + p(ins("new"), MARK_INS) + p(del("old"), MARK_DEL) + p(r("z")),
  "moved text": p(`<w:moveFrom ${by()}>${r("moved")}</w:moveFrom>`, `<w:moveFrom ${by()}/>`) + p(r("middle")) + p(`<w:moveTo ${by()}>${r("moved")}</w:moveTo>`, `<w:moveTo ${by()}/>`) + p(r("end")),
  "table rows": table(row([r("a"), r("b")]), row([ins("c"), ins("d")], `<w:ins ${by()}/>`), row([del("e"), del("f")], `<w:del ${by()}/>`), row([r("g"), r("h")])) + p(r("after")),
  "several table rows": table(row([ins("1"), ins("2")], `<w:ins ${by()}/>`), row([ins("3"), ins("4")], `<w:ins ${by()}/>`), row([r("5"), r("6")]), row([del("7"), del("8")], `<w:del ${by()}/>`), row([del("9"), del("0")], `<w:del ${by()}/>`)) + p(r("after")),
  "a whole new table": p(r("before")) + table(row([ins("a"), ins("b")], `<w:ins ${by()}/>`), row([ins("c"), ins("d")], `<w:ins ${by()}/>`)) + p(r("after")),
  "a whole removed table": p(r("before")) + table(row([del("a"), del("b")], `<w:del ${by()}/>`), row([del("c"), del("d")], `<w:del ${by()}/>`)) + p(r("after")),
  "changes in a cell": table(row([r("a ") + del("b") + ins("c"), r("d")])) + p(r("after")),
  "a removed paragraph before a table": p(r("a")) + p(del("b"), MARK_DEL) + table(row([r("c"), r("d")])) + p(r("e")),
  "a link": p(r("see ") + `<w:hyperlink w:anchor="x">${del("here")}${ins("there")}</w:hyperlink>` + r(" now")),
  "line breaks": p(`<w:r><w:t>one</w:t><w:br/><w:t>two</w:t></w:r>` + del("three") + r("four")),
  "line breaks that came and went": p(r("a") + `<w:ins ${by()}><w:r><w:br/><w:t>b</w:t></w:r></w:ins><w:del ${by()}><w:r><w:br/><w:delText>c</w:delText></w:r></w:del>` + r("d")),
  "a new word before a removed paragraph break": p(r("a ") + ins("b"), MARK_DEL) + p(ins("c") + r(" d")),
  "a removal inside a new table row": table(row([r("a"), r("b")]), row([del("old") + r("new"), ins("x")], `<w:ins ${by()}/>`)) + p(r("after")),
  "an addition inside a removed table row": table(row([r("a"), r("b")]), row([r("old") + ins("new"), del("x")], `<w:del ${by()}/>`)) + p(r("after")),
  "a new paragraph whose break was removed again": p(r("Z "), MARK_DEL) + p(ins("a"), MARK_INS + MARK_DEL) + p(r("b")),
  "nothing but changes": p(del("all of it")) + p(ins("something else")),
};
