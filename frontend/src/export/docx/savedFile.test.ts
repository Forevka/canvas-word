// Word refuses a whole file for one reference to nothing or one id of another form. So this looks
// at every part of the files that we write, from all our example documents. The order and the
// values of the rest are checked by tools/OoxmlValidate, in the CI job `ooxml-validate`.
import "../../layout/test-canvas-setup";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { blankDocument, type Document, type Paragraph } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { everyPlace, everyReview, PIXEL } from "../../everyPlace";
import { CORPUS } from "../../fidelity/corpus";
import { CONTENT_TYPES_XML, documentXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, simpleDocx, styledDocx, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { sampleDoc } from "../../model/sampleDoc";
import { runExport } from "../../review/ooxml/exportReview";
import { elsOf, parsePart, type XmlEl } from "../../review/ooxml/xml";
import { writeDocx } from "./writeDocx";

const REFERENCE = /^r:|^o:relid$/;
const HEX = /^[0-9A-F]{8}$/i;
const GUID = /^\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/i;
/** Ids that there may be once in a part. */
const ONCE = ["w:footnote", "w:endnote", "w:comment", "w:bookmarkStart", "w:abstractNum", "w:num", "w:style"];

function faults(bytes: Uint8Array): string[] {
  const files = unzipSync(bytes);
  const out: string[] = [];
  const all = (n: XmlEl): XmlEl[] => [n, ...elsOf(n).flatMap(all)];
  const read = (path: string): XmlEl[] => all(parsePart(strFromU8(files[path]!), path));
  const types = read("[Content_Types].xml");
  const typed = new Set(types.map((t) => t.attributes.PartName ?? `.${t.attributes.Extension?.toLowerCase()}`));
  const paraIds = new Set<string>();
  for (const path of Object.keys(files)) {
    if (!typed.has(`/${path}`) && !typed.has(path.slice(path.lastIndexOf(".")).toLowerCase()) && path !== "[Content_Types].xml") out.push(`${path} has no type`);
    if (!/\.(xml|rels)$/.test(path)) continue;
    const slash = path.lastIndexOf("/") + 1;
    if (path.endsWith(".rels")) {
      const folder = path.slice(0, slash).replace(/_rels\/$/, "");
      for (const rel of read(path).filter((n) => n.tagName === "Relationship" && n.attributes.TargetMode !== "External")) {
        const target = new URL(rel.attributes.Target!, `file:///${folder}`).pathname.slice(1);
        if (!(target in files)) out.push(`${path}: ${target} is not there`);
      }
      continue;
    }
    const rels = `${path.slice(0, slash)}_rels/${path.slice(slash)}.rels`;
    const ids = rels in files ? read(rels).flatMap((n) => n.attributes.Id ?? []) : [];
    if (new Set(ids).size < ids.length) out.push(`${rels}: an id twice`);
    const seen = new Set<string>();
    for (const n of read(path)) {
      const says = (what: string): number => out.push(`${path}: <${n.tagName}> ${what}`);
      for (const [name, v] of Object.entries(n.attributes)) {
        if (REFERENCE.test(name) && v && !ids.includes(v)) says(`${name}="${v}" is not in its .rels`);
        if (/^(w14:(paraId|textId)|w15:paraId(Parent)?|wp14:(anchorId|editId))$/.test(name) && !(HEX.test(v!) && parseInt(v!, 16) < 0x80000000)) says(`${name}="${v}"`);
        if (name === "w:id" && !/^-?\d+$/.test(v!)) says(`w:id="${v}"`);
      }
      const id = n.attributes["w14:paraId"];
      if (id && path !== "word/commentsExtended.xml" && paraIds.size === paraIds.add(id).size) says(`w14:paraId="${id}" twice`);
      if (n.tagName === "w14:docId" && !HEX.test(n.attributes["w14:val"] ?? "")) says("isn't 8 hex digits");
      if (n.tagName === "w15:docId" && !GUID.test(n.attributes["w15:val"] ?? "")) says("isn't a GUID");
      const own = `${n.tagName} ${n.attributes["w:id"] ?? n.attributes["w:abstractNumId"] ?? n.attributes["w:numId"] ?? n.attributes["w:styleId"]}`;
      if (ONCE.includes(n.tagName) && seen.size === seen.add(own).size) says(`${own} twice`);
    }
  }
  return out;
}

const again = (file: Uint8Array): Uint8Array => {
  const { doc, media } = runImport(file, undefined, { collectMediaBytes: true });
  return writeDocx(doc, Object.fromEntries(media.map((m) => [m.src, m.bytes]))).bytes;
};
const xmlOf = (bytes: Uint8Array, path: string): string => strFromU8(unzipSync(bytes)[path]!);
const pictures = (doc: Document): Record<string, Uint8Array> =>
  Object.fromEntries([PIXEL, ...[...JSON.stringify(doc).matchAll(/"src":"([^"]+)"/g)].map((m) => m[1]!)].map((src) => [src, PNG_1PX]));

describe("every reference and id in a file that we write", () => {
  it.each([["something in every place", everyPlace], ["the showcase", sampleDoc], ["an empty document", blankDocument]])("%s", async (_, make) => {
    const doc = make();
    const saved = (await runExport(doc, "docx", pictures(doc))).bytes;
    expect(faults(saved)).toEqual([]);
    expect(faults(again(saved))).toEqual([]);
  });

  it("with comments and suggestions", async () => {
    const doc = everyPlace();
    expect(faults((await runExport(doc, "docx", pictures(doc), undefined, undefined, everyReview())).bytes)).toEqual([]);
  });

  it.each(Object.entries(CORPUS))("%s, saved again", (_, make) => expect(faults(again(make()))).toEqual([]));

  it.each(["real-word-basic", "real-word-chapter-headers"])("%s, saved again", (name) =>
    expect(faults(again(new Uint8Array(readFileSync(new URL(`../../import/docx/__fixtures__/${name}.docx`, import.meta.url)))))).toEqual([]));

  it("is looked at: a fault is found", () => {
    const { "word/_rels/document.xml.rels": _, ...rest } = unzipSync(writeDocx(sampleDoc()).bytes);
    expect(faults(makeDocx(rest)).length).toBeGreaterThan(0);
  });
});

describe("what Word refused or showed otherwise", () => {
  const withParts = (parts: Record<string, string>, rels: Parameters<typeof relsXml>[0], body = "<w:p/>"): Uint8Array =>
    makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body), "word/_rels/document.xml.rels": relsXml(rels), ...parts });
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

  it("the short id of a document stays one", () => {
    const id = (docId: string): string | undefined => /<w1[45]:docId[^>]*>/.exec(xmlOf(writeDocx({ ...blankDocument(), docId }).bytes, "word/settings.xml"))?.[0];
    expect(id("4A5B6C7D")).toBe('<w14:docId w14:val="4A5B6C7D"/>');
    expect(id("{2E7A3C41-9B0D-4F1E-8A2B-1C3D4E5F6071}")).toBe('<w15:docId w15:val="{2E7A3C41-9B0D-4F1E-8A2B-1C3D4E5F6071}"/>');
    expect(id("something else")).toBeUndefined();
    const settings = `<w:settings ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:docId w14:val="4A5B6C7D"/></w:settings>`;
    const file = withParts({ "word/settings.xml": settings }, [{ id: "rId1", type: REL_TYPES.settings, target: "settings.xml" }]);
    expect(xmlOf(again(file), "word/settings.xml")).toContain('<w14:docId w14:val="4A5B6C7D"/>');
  });

  it("a link in a footnote or an endnote", () => {
    for (const kind of ["footnote", "endnote"] as const) {
      const note = `<w:${kind}s ${W}><w:${kind} w:id="1"><w:p><w:hyperlink r:id="rId1"><w:r><w:t>the page</w:t></w:r></w:hyperlink></w:p></w:${kind}></w:${kind}s>`;
      const file = withParts(
        { [`word/${kind}s.xml`]: note, [`word/_rels/${kind}s.xml.rels`]: relsXml([{ id: "rId1", type: REL_TYPES.hyperlink, target: "https://example.com/", external: true }]) },
        [{ id: "rId1", type: REL_TYPES[`${kind}s`], target: `${kind}s.xml` }],
        `<w:p><w:r><w:${kind}Reference w:id="1"/></w:r></w:p>`,
      );
      const saved = again(file);
      expect(faults(saved)).toEqual([]);
      const [note1] = Object.values(runImport(saved).doc[`${kind}s`]!) as Paragraph[][];
      expect(note1!.flatMap((p) => p.runs).find((r) => r.text === "the page")?.style.link).toBe("https://example.com/");
    }
  });

  it("no automatic space where the style has it", () => {
    const auto = `<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>`;
    const off = `<w:spacing w:before="0" w:after="60" w:beforeAutospacing="0" w:afterAutospacing="0"/>`;
    const styles = stylesPartXml(`<w:style w:type="paragraph" w:styleId="Web"><w:name w:val="Web"/><w:pPr>${auto}</w:pPr></w:style><w:style w:type="paragraph" w:styleId="Own"><w:name w:val="Own"/><w:basedOn w:val="Web"/><w:pPr>${off}</w:pPr></w:style>`);
    const file = styledDocx(`<w:p><w:pPr><w:pStyle w:val="Web"/>${off}</w:pPr></w:p><w:p><w:pPr><w:pStyle w:val="Own"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val="Web"/></w:pPr></w:p>`, styles);
    const spaces = (f: Uint8Array): unknown => runImport(f).doc.blocks.map((b) => (b.kind === "paragraph" ? [b.style.spaceBeforePx, b.style.spaceAfterPx, b.style.spaceBeforeAuto] : b.kind));
    expect(spaces(file)).toEqual([[0, 4, false], [0, 4, false], [14, 14, true]]);
    const saved = again(file);
    expect(spaces(saved)).toEqual(spaces(file));
    expect(xmlOf(saved, "word/styles.xml").match(/w:beforeAutospacing="0"/g)).toHaveLength(1);
  });

  it("a space given to a paragraph that had an automatic one", () => {
    const doc = runImport(simpleDocx(`<w:p><w:pPr><w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr></w:p>`)).doc;
    (doc.blocks[0] as Paragraph).style.spaceAfterPx = 40;
    const xml = xmlOf(writeDocx(doc).bytes, "word/document.xml");
    expect(xml).toContain('w:after="600"');
    expect(xml).toContain('w:beforeAutospacing="1" w:afterAutospacing="0"');
  });

  it("one w:rFonts in a style, shading for its highlight, and the order of a table style", () => {
    const styles = stylesPartXml(
      `<w:style w:type="paragraph" w:styleId="A"><w:name w:val="A"/><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cs="Open Sans" w:hAnsiTheme="minorHAnsi"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:rPr></w:style>` +
        `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>`,
      `<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>`,
    );
    const xml = xmlOf(again(styledDocx("<w:p/>", styles, "<a:theme/>")), "word/styles.xml");
    const style = /<w:style [^>]*w:styleId="A".*?<\/w:style>/.exec(xml)![0];
    expect(style.match(/<w:rFonts/g)).toHaveLength(1);
    expect(style.match(/ w:cs="Open Sans"/g)).toHaveLength(1);
    expect(style).toMatch(/<w:shd w:val="clear" w:color="auto" w:fill="ffff00"\/>/i);
    expect(style).not.toContain("w:highlight");
    expect(xml).toMatch(/<w:tblStylePr w:type="firstRow"><w:pPr>.*?<\/w:pPr><w:rPr>/);
  });

  describe("what a content control can't hold", () => {
    const DROP = '<w:dropDownList><w:listItem w:displayText="One" w:value="1"/></w:dropDownList>';
    const control = (kind: string, content: string): string => `<w:sdt><w:sdtPr><w:tag w:val="t"/><w:dataBinding w:xpath="/a" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
    const run = (text: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
    const p = (content: string): string => `<w:p>${content}</w:p>`;
    const kindIn = (file: Uint8Array): string[] => [.../<w:sdtPr>.*?<\/w:sdtPr>/.exec(xmlOf(file, "word/document.xml"))![0].matchAll(/<(w:text|w:dropDownList|w:dataBinding|w14:checkbox)\b/g)].map((m) => m[1]!);

    it.each([
      ["text of two looks", p(control("<w:text/>", run("One") + run("two", "<w:b/>")))],
      ["a line break", p(control("<w:text/>", '<w:r><w:t>One</w:t><w:br/><w:t>two</w:t></w:r>'))],
      ["a paragraph", control("<w:text/>", p(run("One")))],
    ])("%s is no matter", (_, body) => expect(kindIn(again(simpleDocx(body)))).toEqual(["w:dataBinding", "w:text"]));

    it.each([
      ["two paragraphs", control(DROP, p(run("One")) + p(run("two")))],
      ["a table", control(DROP, "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>")],
      ["a link", p(control(DROP, `<w:hyperlink w:anchor="x">${run("One")}</w:hyperlink>`))],
      ["an equation", p(control(DROP, `${run("x")}<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>y</m:t></m:r></m:oMath>`))],
      ["a link in one that only has a binding", p(control("", `<w:hyperlink w:anchor="x">${run("One")}</w:hyperlink>`))],
      ["a control", p(control(DROP, control("<w:text/>", run("One"))))],
      ["a bookmark in a paragraph", control(DROP, p(`<w:bookmarkStart w:id="1" w:name="b"/>${run("One")}<w:bookmarkEnd w:id="1"/>`))],
    ])("%s: it becomes one for any text", (_, body) => expect(kindIn(again(simpleDocx(body)))).toEqual([]));

    it("a link beside a check box is no matter", () => {
      const box = '<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>';
      expect(kindIn(again(simpleDocx(p(control(box, `${run("x")}<w:hyperlink w:anchor="x">${run("One")}</w:hyperlink>`)))))).toEqual(["w:dataBinding", "w14:checkbox"]);
      expect(kindIn(again(simpleDocx(control(box, p(run("x")) + p(run("y"))))))).toEqual([]);
    });

    it("a comment: its mark is in the paragraph, and not in the control", async () => {
      const saved = async (body: string, from = 0, to = 3): Promise<[string, string[]]> => {
        const { doc } = runImport(simpleDocx(body));
        const at = (offset: number) => ({ blockId: doc.blocks[0]!.id, offset });
        const review = { ...everyReview(), suggestions: [], threads: everyReview().threads.slice(0, 1).map(({ lost: _, ...t }) => ({ ...t, anchor: { start: at(from), end: at(to) } })) };
        const { bytes, warnings } = await runExport(doc, "docx", {}, undefined, undefined, review);
        expect(faults(bytes)).toEqual([]);
        return [xmlOf(bytes, "word/document.xml"), warnings.map((w) => w.code)];
      };
      const [inLine, none] = await saved(p(control(DROP, run("One")) + run(" more")));
      expect(inLine).toContain("<w:dropDownList>");
      const alone = /<w:commentRangeStart [^>]*><w:sdt>.*<\/w:sdt><w:commentRangeEnd [^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:commentReference [^>]*><\/w:r><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t [^>]*> more</;
      expect(inLine).toMatch(alone);
      expect(none).toEqual([]);
      const [grown, said] = await saved(p(control(DROP, run("One")) + run(" more")), 1, 2);
      expect(grown).toMatch(alone);
      expect(said).toEqual(["comments-in-controls"]);
      const [around, warned] = await saved(control(DROP, p(run("One"))));
      expect(around).not.toContain("<w:dropDownList>");
      expect(warned).toEqual(["control-as-rich-text"]);
    });
  });

  it.each(["", ' w:rsid="1"'])("the switches for older versions, in their order%s", (attribute) => {
    const settings = `<w:settings ${W}><w:compat${attribute}><w:noLeading/><w:doNotUseHTMLParagraphAutoSpacing/><w:growAutofit/><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="12"/></w:compat></w:settings>`;
    const saved = again(withParts({ "word/settings.xml": settings }, [{ id: "rId1", type: REL_TYPES.settings, target: "settings.xml" }]));
    expect([...xmlOf(saved, "word/settings.xml").match(/<w:compat>.*<\/w:compat>/)![0].matchAll(/<(w:\w+)/g)].map((m) => m[1])).toEqual(["w:compat", "w:noLeading", "w:doNotUseHTMLParagraphAutoSpacing", "w:growAutofit", "w:compatSetting"]);
  });
});
