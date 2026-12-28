import { bakeReview, rejectSuggestion, acceptSuggestion, shownSuggestions, applyOp, applyReviewOp, parseReview, rebaseReview, serializeReview, textOfRuns, type Block, type Document, type Paragraph, type ReviewLayer } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { documentXml, makeDocx, CONTENT_TYPES_XML, relsXml } from "../../import/docx/fixture";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { box, by, CASES, del, ins, MARK_DEL, MARK_INS, p, r, row, table, wordText } from "./word";

const texts = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((x) => x.cells.flatMap((c) => texts(c.blocks))) : []));
const docx = (body: string, more: Record<string, string> = {}): Uint8Array => makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body), ...more });
const open = (body: string, more?: Record<string, string>): { doc: Document; review: ReviewLayer; warnings: string[] } => {
  const res = runImport(docx(body, more), undefined, { tracked: true, collectMediaBytes: true });
  // As it is after being stored.
  return { doc: res.doc, review: parseReview(serializeReview(res.review!)), warnings: res.warnings.map((w) => w.code) };
};
/** Each change with the text it is about. */
const listed = ({ doc, review }: { doc: Document; review: ReviewLayer }): string[] =>
  review.suggestions.map((s) => {
    const b = doc.blocks.find((x): x is Paragraph => x.id === s.anchor.start.blockId && x.kind === "paragraph");
    return s.kind === "structural" ? `structural ${s.structural!.op.type}` : `${s.kind} "${b ? textOfRuns(b.runs).slice(s.anchor.start.offset, s.anchor.end.offset) : "?"}" ${s.author.firstName}`;
  });

describe("tracked changes from Word", () => {
  it.each(Object.entries(CASES))("%s: accepting and rejecting all gives what Word gives", (_name, body) => {
    const opened = open(body);
    const xml = documentXml(body);
    expect(texts(bakeReview(opened.doc, opened.review, "accept").blocks)).toEqual(wordText(xml, "accept"));
    expect(texts(bakeReview(opened.doc, opened.review, "reject").blocks)).toEqual(wordText(xml, "reject"));
    // Who doesn't ask for them gets the accepted text.
    const plain = runImport(docx(body), undefined, { collectMediaBytes: true });
    expect(texts(plain.doc.blocks)).toEqual(wordText(xml, "accept"));
    expect(plain.review).toBeUndefined();
    expect(plain.warnings.map((w) => w.code)).toContain("tracked-changes");
    expect(JSON.stringify(opened.doc)).not.toContain("_cwrev_");
  });

  it("take a line break for text", () => {
    const o = open(CASES["line breaks that came and went"]!);
    expect(o.doc.blocks.map((b) => textOfRuns((b as Paragraph).runs))).toEqual(["a\vb\vcd"]);
    expect(listed(o)).toEqual(['insert "\vb" Ada', 'delete "\vc" Ada']);
  });

  const added = (runs: string): string => `<w:ins ${by()}>${runs}</w:ins>`;
  const removed = (runs: string): string => `<w:del ${by()}>${runs}</w:del>`;
  it("say so where a page break came or went, which is accepted", () => {
    const PAGE = '<w:r><w:br w:type="page"/></w:r>';
    const came = open(p(r("a") + added(PAGE) + r("b")));
    expect([came.doc.blocks.length, came.review.suggestions, came.warnings]).toEqual([2, [], ["review-breaks"]]);
    const went = open(p(r("a") + removed(PAGE) + r("b")));
    expect([texts(went.doc.blocks), went.review.suggestions, went.warnings]).toEqual([["ab"], [], ["review-breaks"]]);
    expect(JSON.stringify(went.doc.blocks)).not.toContain("pageBreakBefore");
    // The words beside it are tracked as ever.
    const words = open(p(r("a") + removed(r("x") + PAGE + r("y")) + r("b")));
    expect([listed(words), words.warnings]).toEqual([['delete "xy" Ada'], ["review-breaks"]]);
    // One that nobody touched, and one for a line.
    expect(open(p(PAGE + added(r("a") + "<w:r><w:br/></w:r>"))).warnings).toEqual([]);
  });

  it("within the text of a field that is only kept leave that as text, and of all of it are about the field", async () => {
    const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const author = (result: string): string => `${char("begin")}<w:r><w:instrText xml:space="preserve"> AUTHOR </w:instrText></w:r>${char("separate")}${result}${char("end")}`;
    for (const [result, accepted, rejected] of [[removed(r("Ann")) + added(r("Bob")), "By Bob.", "By Ann."], [r("Ann") + added(r(" Lee")), "By Ann Lee.", "By Ann."], [r("Ann") + removed(r(" Lee")), "By Ann.", "By Ann Lee."]]) {
      const o = open(p(r("By ") + author(result!) + r(".")));
      expect(Object.keys(o.doc.fields ?? {})).toEqual([]);
      const saved = wordText(strFromU8(unzipSync((await runExport(o.doc, "docx", {}, undefined, undefined, o.review)).bytes)["word/document.xml"]!), "accept");
      expect(saved).toEqual([accepted]);
      expect((["accept", "reject"] as const).map((how) => texts(bakeReview(o.doc, o.review, how).blocks))).toEqual([[accepted], [rejected]]);
    }
    const whole = open(p(r("By ") + removed(author(r("Ann")).replaceAll("w:t>", "w:delText>").replace("<w:t ", "<w:delText "))));
    expect([Object.keys(whole.doc.fields ?? {}).length, listed(whole)]).toEqual([1, ['delete "Ann" Ada']]);
  });

  it("say so where a field came or went but not what it shows, as with MERGEFORMAT in Word", () => {
    const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const begin = `${char("begin")}<w:r><w:instrText xml:space="preserve"> REF a \\* MERGEFORMAT </w:instrText></w:r>`;
    for (const change of [added, removed]) {
      expect(open(p(change(begin) + char("separate") + r("shown") + change(char("end")))).warnings).toEqual(["review-fields"]);
      expect(open(p(change(begin + char("separate") + char("end")) + r("text"))).warnings).toEqual(["review-fields"]);
      // In one piece or several, but all of it.
      for (const whole of [change(begin + char("separate") + r("shown") + char("end")), change(begin) + change(char("separate")) + change(r("shown")) + change(char("end"))]) {
        const o = open(p(whole));
        expect([listed(o), o.warnings]).toEqual([[`${change === added ? "insert" : "delete"} "shown" Ada`], []]);
      }
    }
    // Only what it shows was changed, or something in front of it.
    expect(open(p(ins("a") + begin + char("separate") + del("old") + ins("new") + char("end"))).warnings).toEqual([]);
  });

  it.each(["PAGE", "NUMPAGES"])("have a %s field that came or went without a warning, also in the file that we save", async (code) => {
    const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const [begin, separate, end] = [`${char("begin")}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`, char("separate"), char("end")];
    for (const change of [added, removed]) {
      let bytes = makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("a ") + change(begin + separate + r("1") + end) + r(" z"))) });
      for (let i = 0; i < 3; i++) {
        const { doc, review, warnings } = runImport(bytes, undefined, { tracked: true });
        expect([review!.suggestions.map((s) => s.kind), warnings]).toEqual([[change === added ? "insert" : "delete"], []]);
        bytes = (await runExport(doc, "docx", {}, undefined, undefined, review)).bytes;
      }
      // Not where what it shows, or would show, wasn't changed.
      expect(open(p(change(begin) + separate + r("1") + change(end))).warnings).toEqual(["review-fields"]);
      expect(open(p(change(begin) + separate + change(end))).warnings).toEqual(["review-fields"]);
    }
  });

  it("keep both of two comments with the same id, which only a damaged file has", () => {
    const comment = (text: string): string => `<w:comment w:id="1" w:author="Ada">${p(r(text))}</w:comment>`;
    const about = (text: string): string => `<w:commentRangeStart w:id="1"/>${r(text)}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`;
    const file = `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${comment("first")}${comment("second")}</w:comments>`;
    const said = (body: string): [string[], string[]] => {
      const o = open(p(body), { "word/comments.xml": file });
      return [o.review.threads.map((t) => `${textOfRuns(t.comments[0]!.body)} ${t.anchor.start.offset}-${t.anchor.end.offset}`), o.warnings];
    };
    expect(said(about("one") + r(" ") + about("two"))).toEqual([["first 0-3", "second 4-7"], []]);
    expect(said(about("one"))).toEqual([["first 0-3"], ["comments-lost"]]);
  });

  it("open in no time where thousands of comments have the same id", () => {
    const n = 5000;
    const file = `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${`<w:comment w:id="1" w:author="Ada">${p(r("x"))}</w:comment>`.repeat(n)}</w:comments>`;
    const place = `<w:commentRangeStart w:id="1"/>${r("a")}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`;
    for (const [body, threads] of [[p(place), 1], [p(place.repeat(10)).repeat(n / 10), n]] as const) {
      const began = performance.now();
      expect(open(body, { "word/comments.xml": file }).review.threads).toHaveLength(threads);
      expect(performance.now() - began).toBeLessThan(10000);
    }
  }, 60000);

  describe("of equations, which Word tracks in each piece", () => {
    const piece = (text: string, tag?: "w:ins" | "w:del"): string => `<m:r>${tag ? `<${tag} ${by()}><w:rPr/><m:t>${text}</m:t></${tag}>` : `<m:t>${text}</m:t>`}</m:r>`;
    const power = (one: string, two: string, tag?: "w:ins" | "w:del"): string =>
      `<m:oMath><m:sSup><m:sSupPr><m:ctrlPr>${tag ? `<${tag} ${by()}><w:rPr><w:i/></w:rPr></${tag}>` : "<w:rPr><w:i/></w:rPr>"}</m:ctrlPr></m:sSupPr><m:e>${one}</m:e><m:sup>${two}</m:sup></m:sSup></m:oMath>`;
    const whole = (tag?: "w:ins" | "w:del"): string => power(piece("x", tag), piece("2", tag), tag);
    const kinds = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
    const result = (o: { doc: Document; review: ReviewLayer }): string[][] => (["accept", "reject"] as const).map((how) => kinds(bakeReview(o.doc, o.review, how)));

    it("in a line", () => {
      const o = open(p(r("one ") + whole("w:ins") + r("two")) + p(r("gone ") + whole("w:del") + r("here")) + p(r("same ") + whole()));
      expect(listed(o)).toEqual(['insert "\ufffc" Ada', 'delete "\ufffc" Ada']);
      expect(result(o)).toEqual([["one \ufffctwo", "gone here", "same \ufffc"], ["one two", "gone \ufffchere", "same \ufffc"]]);
      expect(o.warnings).toEqual([]);
      // It is the same equation as one that nobody touched.
      const equationIn = (i: number): unknown => (o.doc.blocks[i] as Paragraph).runs.find((x) => x.text === "\ufffc")!.style.equation;
      expect(equationIn(0)).toEqual(equationIn(2));
      expect(equationIn(1)).toEqual(equationIn(2));
    });

    it("on a line of its own", () => {
      const line = (tag: "w:ins" | "w:del", mark: string): string => p(`<m:oMathPara>${whole(tag)}</m:oMathPara>`, mark);
      const o = open(p(r("a")) + line("w:ins", MARK_INS) + p(r("b")) + line("w:del", MARK_DEL) + p(r("c")));
      expect(result(o)).toEqual([["a", "equation", "b", "c"], ["a", "b", "equation", "c"]]);
      expect(o.warnings).toEqual([]);
      // Without the end of its line, one that came stays as it is, and one that went is shown in the line.
      const only = open(p(r("a")) + line("w:ins", "") + line("w:del", "") + p(r("c")));
      expect(kinds(only.doc)).toEqual(["a", "equation", "\ufffc", "c"]);
      expect(listed(only)).toEqual(['delete "\ufffc" Ada']);
      expect(only.warnings).toContain("review-equations");
    });

    it("of which only a part changed: it is as it is now, and that is said", () => {
      const o = open(p(r("so ") + power(piece("x") + piece("y", "w:ins"), piece("2") + piece("3", "w:del"))) + p(r("so ") + power(piece("x") + piece("y"), piece("2"))));
      const [changed, same] = o.doc.blocks.map((b) => (b as Paragraph).runs.find((x) => x.text === "\ufffc")!.style.equation);
      expect(changed).toEqual(same);
      expect(o.review.suggestions).toEqual([]);
      expect(o.warnings).toEqual(["review-equations"]);
    });
  });
  it("are shown with who made them and when, one for each edit", () => {
    const o = open(p(r("The ") + del("o") + del("ld ") + ins("new ", "Bob") + ins("er ", "Bob", "2026-03-01T10:00:20Z") + r("text.") + ins("!", "Ada Lovelace", "2026-05-01T10:00:00Z")));
    expect(listed(o)).toEqual(['delete "old " Ada', 'insert "new er " Bob', 'insert "!" Ada']);
    expect(o.review.suggestions[0]).toMatchObject({ author: { id: "word:Ada Lovelace", firstName: "Ada", lastName: "Lovelace" }, createdAt: Date.UTC(2026, 2, 1, 10) });
  });

  it("can be decided one by one, in any order", () => {
    const body = p(r("Keep ") + del("this and"), MARK_DEL) + p(del("that ") + ins("only ") + r("this"));
    const start = open(body);
    const ids = start.review.suggestions.map((s) => s.id);
    for (const [how, decide] of [["accept", acceptSuggestion], ["reject", rejectSuggestion]] as const) {
      for (const order of [ids, [...ids].reverse()]) {
        let { doc, review } = start;
        for (const id of order) {
          const res = decide(doc, review, id);
          for (const op of res?.ops ?? []) {
            const next = applyOp(doc, op);
            doc = next.doc;
            review = rebaseReview(review, next.mapPosition);
          }
          for (const op of res?.reviewOps ?? []) review = applyReviewOp(review, op).layer;
        }
        expect(texts(doc.blocks)).toEqual(wordText(documentXml(body), how));
        expect(review.suggestions).toEqual([]);
      }
    }
  });

  it("that built on each other can be decided alone, whatever else is still open", () => {
    const decide = (o: { doc: Document; review: ReviewLayer }, id: string): Document => {
      let { doc } = o;
      for (const op of rejectSuggestion(doc, o.review, id)!.ops) doc = applyOp(doc, op).doc;
      return doc;
    };
    // The paragraph with the new break has itself been joined to the one before.
    const o = open(p(r("Z "), MARK_DEL) + p(r("a "), MARK_INS) + p(r("b")));
    expect(texts(o.doc.blocks)).toEqual(["Z a ", "b"]);
    const split = o.review.suggestions.find((s) => s.structural?.op.type === "splitParagraph")!;
    expect(texts(decide(o, split.id).blocks)).toEqual(["Z a b"]);
    // A row was removed above the new one.
    const t = open(table(row([r("1"), r("1")], `<w:del ${by()}/>`), row([r("2"), r("2")]), row([r("3"), r("3")], `<w:ins ${by()}/>`), row([r("4"), r("4")])) + p(r("after")));
    const came = t.review.suggestions.find((s) => s.structural?.op.type === "insertTableRow")!;
    expect(texts(decide(t, came.id).blocks)).toEqual(["2", "2", "4", "4", "after"]);
  });

  it("can remove a table that is all there is", () => {
    const o = open(table(row([del("a"), del("b")], `<w:del ${by()}/>`)));
    expect(texts(o.doc.blocks)).toEqual([""]); // a document has a paragraph at least
    expect(texts(bakeReview(o.doc, o.review, "reject").blocks)).toEqual(["a", "b", ""]);
  });

  it("divide a joined paragraph where it was joined, also when all text before that is gone", () => {
    const o = open(p(r("hello"), MARK_DEL) + p(r("world")));
    const id = o.doc.blocks[0]!.id;
    const gone = applyOp(o.doc, { type: "deleteRange", blockId: id, start: 0, end: 5 });
    const review = rebaseReview(o.review, gone.mapPosition);
    expect(texts(bakeReview(gone.doc, review, "reject").blocks)).toEqual(["", "world"]);
  });

  it("don't get in the way of the document's own bookmarks", () => {
    const mark = (name: string, text: string): string => `<w:bookmarkStart w:id="1500000000" w:name="${name}"/>${r(text)}<w:bookmarkEnd w:id="1500000000"/>`;
    const body = p(r("a"), MARK_DEL) + p(mark("_cwrev_99", "target") + ins("!"));
    for (const tracked of [true, false]) {
      const { doc } = runImport(docx(body), undefined, { tracked, collectMediaBytes: true });
      // It is in the paragraph that remains.
      expect(Object.keys(doc.bookmarks!)).toEqual(["_cwrev_99"]);
      expect(doc.bookmarks!._cwrev_99).toMatchObject({ start: { blockId: doc.blocks[0]!.id, offset: 1 }, end: { blockId: doc.blocks[0]!.id, offset: 7 } });
    }
  });

  it("of paragraphs keep how each one looks", () => {
    const looks = (align: string) => `<w:jc w:val="${align}"/>`;
    const o = open(p(del("Title"), MARK_DEL, looks("center")) + p(r("body"), "", looks("both")) + p(r("x"), MARK_INS, looks("right")) + p(r("y"), "", looks("left")));
    const aligned = (d: Document): string[] => d.blocks.map((b) => `${(b as Paragraph).style.align} ${textOfRuns((b as Paragraph).runs)}`);
    expect(aligned(bakeReview(o.doc, o.review, "accept"))).toEqual(["justify body", "right x", "left y"]);
    expect(aligned(bakeReview(o.doc, o.review, "reject"))).toEqual(["center Title", "justify body", "left xy"]);
  });

  it("of formatting can be undone, back to what the style says", () => {
    const styles = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="40"/><w:i/></w:rPr></w:style></w:styles>`;
    const change = (now: string, before: string): string => `<w:r><w:rPr>${now}<w:rPrChange ${by()}><w:rPr>${before}</w:rPr></w:rPrChange></w:rPr><w:t xml:space="preserve">changed</w:t></w:r>`;
    const o = open(p(r("a ") + change("<w:b/><w:sz w:val=\"20\"/>", "") + r(" z"), "", '<w:pStyle w:val="Big"/>') + p(change("", '<w:b/><w:highlight w:val="yellow"/>')), { "word/styles.xml": styles, "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", target: "styles.xml" }]) });
    expect(listed(o)).toEqual(['format "changed" Ada', 'format "changed" Ada']);
    expect(o.doc.blocks).toHaveLength(2);
    const run = (d: Document, block: number, text: string) => (d.blocks[block] as Paragraph).runs.find((x) => x.text.includes(text))!.style;
    expect(run(o.doc, 0, "changed")).toMatchObject({ bold: true, italic: true });
    const before = bakeReview(o.doc, o.review, "reject");
    expect(run(before, 0, "changed")).toEqual(run(before, 0, "a "));
    expect(run(before, 1, "changed")).toMatchObject({ bold: true, highlightColor: expect.anything() });
    expect(run(bakeReview(o.doc, o.review, "accept"), 1, "changed")).not.toHaveProperty("highlightColor");
  });

  it("of paragraphs can be undone, with how their text looked in the old style", () => {
    const styles = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:pPr><w:spacing w:before="400"/></w:pPr><w:rPr><w:sz w:val="40"/></w:rPr></w:style></w:styles>`;
    const was = (pPr: string, who?: string): string => `<w:pPrChange ${by(who)}><w:pPr>${pPr}</w:pPr></w:pPrChange>`;
    const o = open(
      p(r("Title ") + r("bold", "<w:b/>"), "", `<w:pStyle w:val="Big"/>${was('<w:jc w:val="right"/>')}`) + p(r("aligned"), "", `<w:jc w:val="center"/>${was("")}`) + p("", "", `<w:jc w:val="center"/>${was("")}`) + p(r("same"), "", was("")) +
        p(r("one "), MARK_INS) + p(r("two"), "", `<w:jc w:val="center"/>${was('<w:jc w:val="right"/>')}`) + table(row([r("cell")])),
      { "word/styles.xml": styles, "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", target: "styles.xml" }]) },
    );
    expect(o.warnings).not.toContain("review-paragraph-format");
    const looks = (d: Document): unknown[] => d.blocks.flatMap((b) => (b.kind === "paragraph" ? [[b.style.namedStyle, b.style.align, b.style.spaceBeforePx > 0, ...b.runs.map((x) => [x.text, x.style.bold, Math.round(x.style.fontSizePx)])]] : []));
    const small = Math.round((o.doc.blocks[1] as Paragraph).runs[0]!.style.fontSizePx);
    expect(small).toBeLessThan(27);
    expect(looks(bakeReview(o.doc, o.review, "accept")).slice(0, 3)).toEqual([["Big", "left", true, ["Title ", false, 27], ["bold", true, 27]], [undefined, "center", false, ["aligned", false, small]], [undefined, "center", false, expect.anything()]]);
    const before = bakeReview(o.doc, o.review, "reject");
    expect(looks(before).slice(0, 2)).toEqual([[undefined, "right", false, ["Title ", false, small], ["bold", true, small]], [undefined, "left", false, ["aligned", false, small]]]);
    expect(before.blocks.map((b) => b.kind === "paragraph" && `${b.style.align} ${textOfRuns(b.runs)}`)).toEqual(["right Title bold", "left aligned", "left ", "left same", "right one two", false]);
    // The title is one change, with its text.
    const shown = shownSuggestions(o.doc, o.review);
    expect(shown.filter((s) => s.anchor.start.blockId === o.doc.blocks[0]!.id)).toHaveLength(1);
  });

  it("of formatting in a row that went come back with it, as it was", () => {
    const bold = `<w:r><w:rPr><w:b/><w:rPrChange ${by("Ben")}><w:rPr/></w:rPrChange></w:rPr>`;
    const o = open(table(row([r("a"), r("b")]), row([`<w:del ${by()}>${bold}<w:delText>c</w:delText></w:r></w:del>`, del("d")], `<w:del ${by()}/>`)) + p(r("after")));
    const back = bakeReview(o.doc, o.review, "reject").blocks[0] as Extract<Block, { kind: "table" }>;
    const cell = back.rows[1]!.cells[0]!.blocks[0] as Paragraph;
    expect([textOfRuns(cell.runs), cell.runs[0]!.style.bold]).toEqual(["c", false]);
    expect(o.warnings).toContain("review-removed-rows");
  });

  it("of text whose look had changed before it was replaced go back to the first look", () => {
    const old = `<w:del ${by()}><w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange></w:rPr><w:delText>word</w:delText></w:r></w:del>`;
    const o = open(p(old + `<w:ins ${by()}>${r("word", "<w:i/>")}</w:ins>`, "", `<w:jc w:val="center"/><w:pPrChange ${by()}><w:pPr/></w:pPrChange>`));
    const looks = (how: "accept" | "reject"): unknown[] => (bakeReview(o.doc, o.review, how).blocks[0] as Paragraph).runs.filter((x) => x.text).map((x) => [x.text, x.style.bold, x.style.italic]);
    expect([looks("reject"), looks("accept")]).toEqual([[["word", false, false]], [["word", false, true]]]);
  });

  it("open where only the paragraph mark behind a picture was added or deleted, and say so", () => {
    for (const mark of [MARK_DEL, MARK_INS]) {
      const o = open(p(r("a")) + p(box(p(r("in it"))), mark) + p(r("b")));
      expect([o.doc.blocks.map((b) => b.kind), o.review.suggestions, o.warnings]).toEqual([["paragraph", "shape", "paragraph"], [], ["review-paragraph-marks"]]);
    }
  });

  it("in a text box are accepted, with a warning", () => {
    const o = open(p(r("a")) + p(box(p(r("in ") + ins("new ") + del("old")))) + p(r("b")));
    expect([JSON.stringify(o.doc.blocks[1]).match(/"text":"[^"]*"/g)!.join(), o.review.suggestions, o.warnings]).toEqual(['"text":"in new "', [], ["review-outside-body"]]);
  });

  it("of formatting that makes no difference here are reported", () => {
    const change = (now: string, before: string): string => p(`<w:r><w:rPr>${now}<w:rPrChange ${by()}><w:rPr>${before}</w:rPr></w:rPrChange></w:rPr><w:t>word</w:t></w:r>`);
    const o = open(change("<w:webHidden/>", ""));
    expect([o.review.suggestions, o.warnings]).toEqual([[], ["review-unseen-format"]]);
    expect(open(change("<w:b/>", "<w:b/>")).warnings).toEqual([]);
  });

  it("of pictures aren't taken for a change of how text looks", () => {
    const picture = (tag: string): string => `<w:${tag} ${by()}><w:r><w:drawing/></w:r></w:${tag}>`;
    const o = open(p(r("a") + picture("del") + picture("ins"), "", `<w:jc w:val="center"/><w:pPrChange ${by()}><w:pPr/></w:pPrChange>`));
    expect(o.warnings).toContain("review-images");
    expect(o.review.suggestions.filter((s) => s.kind === "format")).toEqual([]);
  });

  it("were made when the file says in UTC, and without that at the time it gives", () => {
    const at = (more: string): number[] => open(p(r("a") + `<w:ins ${by()}${more}>${r("b")}</w:ins>`) + p(r("c"), `<w:del ${by()}${more}/>`) + p(r("d"))).review.suggestions.map((s) => s.createdAt);
    expect(at(' w16du:dateUtc="2026-03-01T08:00:07Z"')).toEqual([Date.UTC(2026, 2, 1, 8, 0, 7), Date.UTC(2026, 2, 1, 8, 0, 7)]);
    for (const more of ["", ' w16du:dateUtc=""', ' w16du:dateUtc="nonsense"', ' w16du:dateUtc="0001-01-01T00:00:00Z"', ' w16du:dateUtc="+275760-01-01T00:00:00Z"']) expect(at(more)).toEqual([Date.UTC(2026, 2, 1, 10), Date.UTC(2026, 2, 1, 10)]);
  });

  it("keep a time before 1970, but not one that says that it isn't known", () => {
    const at = (date: string): number => open(p(r("a") + ins("b", undefined, date))).review.suggestions[0]!.createdAt;
    expect(at("1969-12-31T23:59:59Z")).toBe(-1000);
    expect(at("1903-05-01T12:00:00Z")).toBe(Date.UTC(1903, 4, 1, 12));
    for (const none of ["0001-01-01T00:00:00Z", "1601-01-01T00:00:00Z", "1899-12-30T00:00:00Z", "1900-01-01T00:00:00Z", "+275760-01-01T00:00:00Z", "nonsense"]) expect(at(none), none).toBe(0);
  });

  it("that can't be shown are reported, not lost silently", () => {
    const { warnings } = open(
      p(`<w:moveFrom ${by()}>${r("x")}</w:moveFrom>`) + p(r("y"), "", `<w:jc w:val="center"/><w:pPrChange ${by()}><w:pPr/></w:pPrChange>`) +
        `<w:tbl><w:tblPr><w:tblPrChange ${by()}><w:tblPr/></w:tblPrChange></w:tblPr>${row([r("a")])}</w:tbl>` +
        p(`<w:del ${by()}><w:r><w:drawing/></w:r></w:del>`) + `<w:sectPr><w:sectPrChange ${by()}/></w:sectPr>`,
      { "word/header1.xml": `<w:hdr>${p(ins("h"))}</w:hdr>` },
    );
    expect(warnings).toEqual(expect.arrayContaining(["review-moves", "review-table-format", "review-images", "review-section-format", "review-outside-body"]));
  });
});

describe("comments from Word", () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const comment = (id: number, who: string, para: string, text: string, date = "2026-03-01T10:00:00Z"): string =>
    `<w:comment w:id="${id}" w:author="${who}" w:date="${date}" w:initials="X"><w:p w14:paraId="0000000${id}"><w:r><w:annotationRef/></w:r>${text}</w:p>${para}</w:comment>`;
  const reference = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
  const parts = {
    "word/comments.xml": `<w:comments ${W}>${comment(1, "Ada Lovelace", "", r("Is this ") + r("right", "<w:b/>") + r("?"))}${comment(3, "Ada Lovelace", "", r("Yes &amp; no"), "2026-03-03T10:00:00Z")}${comment(2, "Bob", "", r("I think so"), "2026-03-02T10:00:00Z")}${comment(4, "Bob", `<w:p w14:paraId="00000005">${r("twice")}</w:p>`, r("Here"))}</w:comments>`,
    "word/commentsExtended.xml": `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000003" w15:paraIdParent="00000001" w15:done="1"/></w15:commentsEx>`,
  };
  const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
  const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/>${reference(id)}`;
  const body = p(r("Some ") + start(1) + start(2) + start(3) + r("important") + del(" old")) + p(r("text") + end(1) + end(2) + end(3) + r(" here")) + p(r("point") + reference(4) + r("ed"));

  it("become threads with their replies, state and place", () => {
    const o = open(body, parts);
    const [first, second] = o.review.threads;
    expect(o.review.threads).toHaveLength(2);
    expect(first!.status).toBe("resolved");
    expect(first!.comments.map((c) => `${c.author.firstName}: ${textOfRuns(c.body)}`)).toEqual(["Ada: Is this right?", "Bob: I think so", "Ada: Yes & no"]);
    expect(first!.comments[0]!.body.map((x) => x.style.bold)).toEqual([false, true, false]);
    expect(first!.anchor).toEqual({ start: { blockId: o.doc.blocks[0]!.id, offset: 5 }, end: { blockId: o.doc.blocks[1]!.id, offset: 4 } });
    expect(second).toMatchObject({ status: "open", anchor: { start: { offset: 5 }, end: { offset: 5 } } });
    expect(textOfRuns(second!.comments[0]!.body)).toBe("Here\ntwice");
    expect(o.warnings).toEqual([]);
  });

  it("were made when the file says in UTC, and without that at the time it gives", () => {
    const cid = (n: string) => `<w16cid:commentId w16cid:paraId="0000000${n}" w16cid:durableId="2BC0000${n}"/>`;
    const cex = (n: string, utc?: string) => `<w16cex:commentExtensible w16cex:durableId="2bc0000${n}"${utc ? ` w16cex:dateUtc="${utc}"` : ""}/>`;
    const ids = `<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">${["1", "2", "3", "5"].map(cid).join("")}</w16cid:commentsIds>`;
    const utc = `<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">${cex("1", "2026-03-01T08:00:07Z")}${cex("2", "nonsense")}${cex("3")}${cex("5", "2026-03-01T08:30:00")}${cex("9", "2026-03-01T08:00:00Z")}</w16cex:commentsExtensible>`;
    const times = (more: object) => open(body, { ...parts, ...more }).review.threads.flatMap((t) => t.comments.map((c) => new Date(c.createdAt).toISOString().slice(5, 19)));
    const given = ["03-01T10:00:00", "03-02T10:00:00", "03-03T10:00:00", "03-01T10:00:00"];
    expect(times({})).toEqual(given);
    expect(times({ "word/commentsExtensible.xml": utc })).toEqual(given);
    expect(times({ "word/commentsIds.xml": ids, "word/commentsExtensible.xml": utc })).toEqual(["03-01T08:00:07", given[1], given[2], "03-01T08:30:00"]);
    for (const unknown of ["0001-01-01T00:00:00Z", "+275760-01-01T00:00:00Z"]) expect(times({ "word/commentsIds.xml": ids, "word/commentsExtensible.xml": utc.replaceAll(/dateUtc="[^"]*"/g, `dateUtc="${unknown}"`) })).toEqual(given);
    // Without an id there is no telling whose time it is.
    for (const none of ["", 'durableId=""']) {
      const [a, b] = [ids, utc].map((xml) => xml.replaceAll(/w16c(id|ex):durableId="[^"]*"/g, (_, part: string) => none && `w16c${part}:${none}`));
      expect(times({ "word/commentsIds.xml": a, "word/commentsExtensible.xml": b })).toEqual(given);
    }
  });

  it("keep their place in a table row that came or went", () => {
    const about = r("on ") + start(1) + r("this") + end(1);
    const files = { "word/comments.xml": parts["word/comments.xml"] };
    const came = open(table(row([r("a"), r("b")]), row([about, r("d")], `<w:ins ${by()}/>`)) + p(r("after")), files);
    const cell = came.doc.blocks[0]!.kind === "table" && came.doc.blocks[0]!.rows[1]!.cells[0]!.blocks[0]!;
    expect(came.review.threads.map((t) => t.anchor)).toEqual([{ start: { blockId: cell && cell.id, offset: 3 }, end: { blockId: cell && cell.id, offset: 7 } }]);
    // The row is gone, but not what somebody said about it.
    expect(open(table(row([r("a"), r("b")]), row([about, r("d")], `<w:del ${by()}/>`)) + p(r("after")), files).review.threads).toHaveLength(1);
  });

  it("are reported when nobody asked for them", () => {
    const res = runImport(docx(body, parts), undefined, { collectMediaBytes: true });
    expect(res.warnings.map((w) => w.code)).toEqual(expect.arrayContaining(["comments", "tracked-changes"]));
    expect(texts(res.doc.blocks)).toEqual(["Some important", "text here", "pointed"]);
  });
});
