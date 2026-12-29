// Test helper: what Word makes of a reviewed document, worked out on the XML itself and
// without any of our code, so that it can be compared with what the editor makes of it.
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect } from "vitest";
import { child, elsOf, find, isEl, make, parsePart, without, writePart, type XmlChild, type XmlEl } from "./xml";

/** The text of each paragraph after accepting or rejecting everything, in the body or another story. */
export function wordText(documentXml: string, how: "accept" | "reject", where = "w:body"): string[] {
  const gone = how === "accept" ? ["w:del", "w:moveFrom"] : ["w:ins", "w:moveTo"];
  const text = (n: XmlEl): string => elsOf(n).map((c) => {
    if (gone.includes(c.tagName) || c.tagName === "w:pPr") return "";
    if (c.tagName === "w:t" || c.tagName === "w:delText") return c.children.join("");
    if (c.tagName === "w:tab") return "\t";
    if (c.tagName === "w:br" || c.tagName === "w:cr") return "\v";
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
        const rows = elsOf(c).filter((r) => r.tagName === "w:tr" && !gone.some((t) => child(child(r, "w:trPr"), t)));
        if (rows.length > 0) flush(); // if it is gone, the paragraph goes on behind it
        for (const tr of rows) {
          for (const tc of elsOf(tr).filter((x) => x.tagName === "w:tc")) out.push(...story(tc));
        }
      } else if (c.tagName === "w:sdt" || c.tagName === "w:sdtContent") out.push(...story(c));
    }
    flush();
    return out;
  };
  return story(find(parsePart(documentXml, "document.xml"), where)!);
}

// ---- reviewed documents, as Word writes them ----

export const by = (who = "Ada Lovelace", date = "2026-03-01T10:00:00Z"): string => `w:id="1" w:author="${who}" w:date="${date}"`;
export const r = (text: string, rPr = ""): string => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const ins = (text: string, who?: string, date?: string): string => `<w:ins ${by(who, date)}>${r(text)}</w:ins>`;
export const del = (text: string, who?: string, date?: string): string => `<w:del ${by(who, date)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
export const p = (content: string, mark = "", pPr = ""): string => `<w:p>${mark || pPr ? `<w:pPr>${pPr}${mark ? `<w:rPr>${mark}</w:rPr>` : ""}</w:pPr>` : ""}${content}</w:p>`;
export const MARK_INS = `<w:ins ${by()}/>`;
export const MARK_DEL = `<w:del ${by()}/>`;
/** A run with a text box, in the line or beside the text. */
export const box = (inner: string, inLine = true): string => {
  const place = `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`;
  const [tag, attrs, before, wrap] = inLine ? ["wp:inline", "", "", ""] : ["wp:anchor", ` simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"`, place, `<wp:wrapSquare wrapText="bothSides"/>`];
  const shape = `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;
  return `<w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><${tag} distT="0" distB="0" distL="0" distR="0"${attrs}>${before}<wp:extent cx="2000000" cy="900000"/>${wrap}<wp:docPr id="9" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${shape}</a:graphicData></a:graphic></${tag}></w:drawing></w:r>`;
};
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

/** What Word makes of a file when it accepts or rejects everything, worked out on the XML. */
export function settle(bytes: Uint8Array, how: "accept" | "reject"): Uint8Array {
  const [gone, stays] = how === "accept" ? [["w:del", "w:moveFrom"], ["w:ins", "w:moveTo"]] : [["w:ins", "w:moveTo"], ["w:del", "w:moveFrom"]];
  const old = (props: XmlEl | undefined, tag: string): void => {
    const change = child(props, tag);
    if (!change) return;
    if (how === "reject") {
      const keep = tag === "w:pPrChange" ? elsOf(props!).filter((c) => c.tagName === "w:rPr" || c.tagName === "w:sectPr") : [];
      props!.children = [...(elsOf(change)[0]?.children ?? []), ...keep];
    } else without(props!, tag);
  };
  const inside = (nodes: XmlChild[]): XmlChild[] => nodes.flatMap((c): XmlChild[] => {
    if (!isEl(c)) return [c];
    if (gone.includes(c.tagName) || /^w:move(?:From|To)Range/.test(c.tagName)) return [];
    if (stays.includes(c.tagName)) return inside(c.children);
    if (c.tagName === "w:delText") c.tagName = "w:t";
    if (c.tagName === "w:delInstrText") c.tagName = "w:instrText";
    if (c.tagName === "w:r") old(child(c, "w:rPr"), "w:rPrChange");
    c.children = c.tagName === "w:pPr" ? c.children : c.tagName === "w:txbxContent" ? story(c.children) : inside(c.children);
    return [c];
  });
  const story = (nodes: XmlChild[]): XmlChild[] => {
    const out: XmlChild[] = [];
    let open: XmlChild[] = [];
    for (const c of nodes) {
      if (!isEl(c)) { out.push(c); continue; }
      if (c.tagName === "w:p") {
        const pPr = child(c, "w:pPr");
        const mark = child(pPr, "w:rPr");
        const ends = elsOf(mark ?? make("")).some((x) => gone.includes(x.tagName));
        const content = inside(c.children.filter((x) => x !== pPr));
        if (ends) { open.push(...content); continue; }
        old(pPr, "w:pPrChange");
        if (mark) without(mark, "w:ins", "w:del", "w:moveFrom", "w:moveTo");
        c.children = [...(pPr ? [pPr] : []), ...open, ...content];
        open = [];
      } else if (c.tagName === "w:tbl") {
        c.children = c.children.filter((r) => !isEl(r) || r.tagName !== "w:tr" || !elsOf(child(r, "w:trPr") ?? make("")).some((x) => gone.includes(x.tagName)));
        for (const tr of elsOf(c)) without(child(tr, "w:trPr") ?? make(""), "w:ins", "w:del");
        for (const tr of elsOf(c).filter((x) => x.tagName === "w:tr")) for (const tc of elsOf(tr).filter((x) => x.tagName === "w:tc")) tc.children = story(tc.children);
        if (!elsOf(c).some((x) => x.tagName === "w:tr")) continue;
      } else if (c.tagName === "w:sdt" || c.tagName === "w:sdtContent") c.children = story(c.children);
      out.push(c);
    }
    expect(open.filter((x) => isEl(x) && x.tagName === "w:r")).toEqual([]);
    return out;
  };
  const parts = unzipSync(bytes);
  for (const name of Object.keys(parts)) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)) continue;
    const root = parsePart(strFromU8(parts[name]!), name);
    const top = elsOf(root).find((e) => !e.tagName.startsWith("?"))!;
    for (const s of name.includes("document") ? elsOf(top).filter((e) => e.tagName === "w:body") : name.includes("notes") ? elsOf(top) : [top]) s.children = story(s.children);
    const text = writePart(root);
    expect(text).not.toMatch(/w:(?:ins|del|moveFrom|moveTo|delText|rPrChange|pPrChange)\b/);
    parts[name] = strToU8(text);
  }
  return zipSync(parts);
}
