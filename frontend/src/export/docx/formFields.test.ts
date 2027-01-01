// Form fields of Word's older kind: shown, ticked, chosen from and filled in here, and in the
// file that is saved the same fields that they were, as Word writes them itself.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyEdit, applyOps, applyReviewOp, bakeReview, emptyReview, FORM_BLANK, isFormField, paragraphsOf, rebaseReview, textOfRuns, type DocPosition, type Document, type SdtProps } from "@cw/shared";
import { besideFormChoice, deleteBackward, insertText, keepingFormField, reorderPageGroupCmd, selectedFormField, setSdtContent, splitAtFormField, toggleCharStyle, toggleSdtCheckbox } from "../../editor/commands";
import { createSdtPopup } from "../../editor/sdtPopup";
import type { Command } from "../../editor/state";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import { selectionRects } from "../../layout/geometry";
import { intercept } from "../../review/intercept";
import { runExport } from "../../review/ooxml/exportReview";
import { runImport as runReviewedImport } from "../../review/ooxml/importReview";
import { settle } from "../../review/ooxml/word";
import { writeDocx } from "./writeDocx";

const t = (s: string): string => `<w:r><w:t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${s}</w:t></w:r>`;
const p = (...inner: string[]): string => `<w:p>${inner.join("")}</w:p>`;
const data = (name: string, kind: string, enabled = "<w:enabled/>"): string => `<w:ffData><w:name w:val="${name}"/>${enabled}<w:calcOnExit w:val="0"/>${kind}</w:ffData>`;
const begin = (ff: string): string => (ff ? `<w:r><w:fldChar w:fldCharType="begin">${ff}</w:fldChar></w:r>` : `<w:r><w:fldChar w:fldCharType="begin"/></w:r>`);
const code = (s: string): string => `<w:r><w:instrText xml:space="preserve"> ${s} </w:instrText></w:r>`;
const [SEPARATE, END] = [`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`, `<w:r><w:fldChar w:fldCharType="end"/></w:r>`];
const field = (kind: string, ff: string, result = ""): string => begin(ff) + code(kind) + SEPARATE + result + END;
const boxed = (name: string, state = ""): string => data(name, `<w:checkBox><w:sizeAuto/><w:default w:val="0"/>${state}</w:checkBox>`);
const box = (name: string, state = ""): string => field("FORMCHECKBOX", boxed(name, state));
const entries = `<w:listEntry w:val="Red"/><w:listEntry w:val="Blue"/><w:listEntry w:val=" "/>`;
const list = (state = ""): string => field("FORMDROPDOWN", data("List", `<w:ddList>${state}${entries}</w:ddList>`));
const text = (result: string, name = "Text"): string => field("FORMTEXT", data(name, `<w:textInput><w:maxLength w:val="16"/></w:textInput>`), result);

const read = (body: string) => runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) }));
const open = (body: string): Document => read(body).doc;
const xmlOf = (bytes: Uint8Array): string => {
  const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
  return xml.slice(xml.indexOf("<w:body>") + 8, xml.lastIndexOf("<w:sectPr")).replace(/<w:rPr>.*?<\/w:rPr>|<w:pPr>.*?<\/w:pPr>|<w:pPr\/>/gs, "");
};
const saved = (doc: Document): string => xmlOf(writeDocx(doc).bytes);
const lines = (doc: Document): string[] => [...paragraphsOf(doc)].map((x) => textOfRuns(x.runs));
const forms = (doc: Document): [string, SdtProps][] => Object.entries(doc.sdts ?? {}).filter(([, x]) => isFormField(x));
const at = (doc: Document, i: number, offset: number): DocPosition => ({ blockId: [...paragraphsOf(doc)][i]!.id, offset });
function run(doc: Document, command: Command, from: DocPosition, to = from): Document {
  const done = command({ doc, selection: { anchor: from, focus: to } } as never);
  return done ? applyOps(doc, done.ops) : doc;
}

describe("a form field", () => {
  it("is shown as Word shows it", () => {
    const doc = open(
      p(box("a"), t(" no")) + p(box("b", "<w:checked/>"), t(" yes")) + p(box("c", `<w:checked w:val="0"/>`)) +
      p(field("FORMCHECKBOX", data("d", `<w:checkBox><w:size w:val="30"/><w:default w:val="1"/></w:checkBox>`))) + p(field("FORMCHECKBOX", "")) +
      p(field("FORMCHECKBOX", boxed("e", "<w:checked/>"), t("not shown"))) + p(begin(boxed("f")), code("FORMCHECKBOX"), END) +
      p(t("A "), list(`<w:result w:val="1"/>`), t(".")) + p(list(`<w:default w:val="1"/>`)) + p(list()) + p(list(`<w:result w:val="2"/>`)) + p(list(`<w:result w:val="9"/>`)) +
      p(t("Name: "), text(t("Ada"))) + p(text("")) + p(text(t(FORM_BLANK))),
    );
    expect(lines(doc)).toEqual(["☐ no", "☒ yes", "☐", "☒", "☐", "☒", "☐", "A Blue.", "Blue", "Red", " ", "Red", "Name: Ada", FORM_BLANK, FORM_BLANK]);
    expect(forms(doc).map(([, x]) => !!x.placeholder)).toEqual([...Array(13).fill(false), true, true]);
  });

  it("is the same one in the file that is saved", () => {
    const body =
      p(t("One "), box("a"), t(" two "), box("b", "<w:checked/>")) + p(t("A "), list(`<w:result w:val="1"/>`)) + p(list(`<w:default w:val="1"/>`)) + p(list()) +
      p(t("Name: "), text(t("Ada")), t(".")) + p(text(t(FORM_BLANK), "")) + p(field("FORMCHECKBOX", ""), t(" plain")) +
      p(field("FORMTEXT", data("n", `<w:textInput><w:type w:val="number"/><w:default w:val="7"/><w:format w:val="0.00"/></w:textInput>`), t("7.00")));
    const doc = open(body);
    expect(saved(doc)).toBe(body);
    expect(saved(open(body))).toBe(body);
    expect(writeDocx(doc).warnings).toEqual([]);
  });

  it("with an empty entry in its list has a blank there in the file, which Word opens", () => {
    const body = p(list(`<w:result w:val="2"/>`)) + p(list());
    const doc = open(body.replaceAll('w:val=" "', 'w:val=""'));
    expect(lines(doc)).toEqual([FORM_BLANK, "Red"]);
    expect(saved(doc)).toBe(body);
    expect(writeDocx(doc).warnings).toEqual([]);
  });

  it("has what was ticked, chosen and filled in", () => {
    let doc = open(p(box("a"), t(" "), box("b", "<w:checked/>"), t(" "), field("FORMCHECKBOX", "")) + p(list()) + p(text(t(FORM_BLANK))));
    const [a, b, bare, choice, name] = forms(doc).map(([id]) => id) as [string, string, string, string, string];
    for (const command of [toggleSdtCheckbox(a), toggleSdtCheckbox(b), toggleSdtCheckbox(bare), setSdtContent(choice, "Blue"), setSdtContent(name, "Ada")]) doc = run(doc, command, at(doc, 0, 0));
    expect(lines(doc)).toEqual(["☒ ☐ ☒", "Blue", "Ada"]);
    expect(saved(doc)).toBe(
      p(box("a", "<w:checked/>"), t(" "), box("b", `<w:checked w:val="0"/>`), t(" "), box("", "<w:checked/>")) + p(list(`<w:result w:val="1"/>`)) + p(text(t("Ada"))),
    );
    // And back again.
    doc = run(run(doc, toggleSdtCheckbox(a), at(doc, 0, 0)), setSdtContent(choice, "Red"), at(doc, 0, 0));
    expect(saved(doc)).toContain(p(list()));
    expect(lines(open(saved(doc)))).toEqual(["☐ ☐ ☒", "Red", "Ada"]);
  });

  it("that the form's author has switched off can't be ticked", () => {
    const doc = open(p(field("FORMCHECKBOX", data("a", "<w:checkBox><w:sizeAuto/></w:checkBox>", `<w:enabled w:val="0"/>`))));
    expect(run(doc, toggleSdtCheckbox(forms(doc)[0]![0]), at(doc, 0, 0))).toBe(doc);
    expect(saved(doc)).toContain(`<w:enabled w:val="0"/>`);
  });

  it("keeps the bookmark that has its name, and those beside it", () => {
    const mark = (id: number, name: string, inner: string): string => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;
    const native = (id: number, name: string, ff: string, kind: string, result = ""): string => begin(ff) + mark(id, name, code(kind) + SEPARATE + result + END);
    const doc = open(p(native(0, "a", boxed("a"), "FORMCHECKBOX"), t(" and "), native(1, "Text", data("Text", "<w:textInput/>"), "FORMTEXT", t("Ada") + t(" L")), mark(2, "after", t(" on"))));
    const xml = saved(doc).replace(/ w:id="\d+"/g, "");
    const around = (name: string, inner: string): string => `<w:bookmarkStart w:name="${name}"/>${inner}<w:bookmarkEnd/>`;
    expect(xml).toBe(p(around("a", box("a")), t(" and "), around("Text", field("FORMTEXT", data("Text", "<w:textInput/>"), t("Ada L"))), around("after", t(" on"))));
  });

  it("can have several paragraphs of text", () => {
    const [first, last] = [begin(data("Long", "<w:textInput/>")) + code("FORMTEXT") + SEPARATE, END];
    const body = p(t("Long: "), first, t("one")) + p() + p(t("two")) + p(t("three"), last, t(" after"));
    const doc = open(body);
    expect(lines(doc)).toEqual(["Long: one", "", "two", "three after"]);
    expect(forms(doc)).toHaveLength(1);
    expect(saved(doc)).toBe(body);
  });

  it("is text, and says so, where it goes around a table", () => {
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(t("cell"), box("in"))}</w:tc></w:tr></w:tbl>`;
    const { doc, warnings } = read(p(begin(data("Long", "<w:textInput/>")), code("FORMTEXT"), SEPARATE, t("one")) + cell + p(t("two"), END));
    expect(lines(doc)).toEqual(["one", "cell☐", "two"]);
    expect(warnings.map((w) => w.code)).toContain("form-fields");
    expect(forms(doc).map(([, x]) => x.type)).toEqual(["checkbox"]);
  });

  it("within the text of a link is one, and within another field shows what it says", () => {
    const linked = begin("") + code(`HYPERLINK "https://example.com"`) + SEPARATE + t("see ") + box("a", "<w:checked/>") + END;
    expect(saved(open(p(linked)))).toContain(box("a", "<w:checked/>"));
    const { doc, warnings } = read(p(begin("") + code("DATE") + SEPARATE + t("5 May ") + box("a", "<w:checked/>") + END));
    expect(lines(doc)).toEqual(["5 May ☒"]);
    expect(warnings.map((w) => w.code)).toContain("form-fields");
  });

  it("stays in the content control and the table that it is in", () => {
    const control = (inner: string): string => `<w:sdt><w:sdtPr><w:alias w:val="Around"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const xml = saved(open(p(t("x "), control(t("in ") + box("a") + t(" it") + text(t("Ada"))))));
    expect(xml).toBe(p(t("x "), control(t("in ") + box("a") + t(" it") + text(t("Ada")))));
  });

  it("is saved as a content control if what it carries isn't a field", () => {
    const doc = open(p(box("a")));
    const [[id, props]] = forms(doc) as [[string, SdtProps]];
    const bad: Record<string, string>[] = [
      { ...props.carried, "w:instrText": "<w:instrText> INCLUDETEXT c:/x </w:instrText>" }, { ...props.carried, "w:instrText": "<w:instrText> FORMTEXT </w:instrText>" },
      { "w:fldChar": "<w:fldChar/><w:p/>", "w:instrText": props.carried!["w:instrText"]! }, { "w:fldChar": props.carried!["w:fldChar"]! },
    ];
    for (const carried of bad) {
      const xml = saved({ ...doc, sdts: { [id]: { ...props, carried } } });
      expect(xml).toContain("w14:checkbox");
      expect(xml).not.toContain("instrText");
    }
    const ends = { ...props.carried, "w:fldChar": props.carried!["w:fldChar"]!.replace(`"begin"`, `"end"`) };
    expect(saved({ ...doc, sdts: { [id]: { ...props, carried: ends } } })).toBe(p(box("a")));
  });

  it("whose entry is changed to no entry is text, and the file says so", () => {
    const doc = open(p(list()));
    const { bytes, warnings } = writeDocx(run(doc, setSdtContent(forms(doc)[0]![0], "Green"), at(doc, 0, 0)));
    expect(xmlOf(bytes)).toBe(p(t("Green")));
    expect(warnings.map((w) => w.code)).toEqual(["form-field-text"]);
  });
});

describe("writing in a form", () => {
  it("beside a box or a choice isn't in it", () => {
    for (const body of [p(box("a")), p(list())]) {
      const doc = open(body);
      const end = lines(doc)[0]!.length;
      expect(besideFormChoice(doc, at(doc, 0, end))).toBe(true);
      expect(saved(run(doc, insertText("x"), at(doc, 0, end)))).toBe(p(body.slice(5, -6), t("x")));
      expect(saved(run(doc, insertText("x"), at(doc, 0, 0)))).toBe(p(t("x"), body.slice(5, -6)));
    }
    expect(besideFormChoice(open(p(list())), at(open(p(list())), 0, 1))).toBe(false);
  });

  it("replaces all of a text field, and leaves it empty when all is deleted", () => {
    const doc = open(p(t("Name: "), text(t("Ada"))));
    const [id] = forms(doc)[0]!;
    const whole = { anchor: at(doc, 0, 6), focus: at(doc, 0, 9) };
    expect(selectedFormField({ doc, selection: whole })).toBe(id);
    expect(selectedFormField({ doc, selection: { ...whole, focus: at(doc, 0, 8) } })).toBeNull();
    const empty = run(doc, keepingFormField(deleteBackward()), whole.anchor, whole.focus);
    expect([lines(empty), empty.sdts![id]!.placeholder]).toEqual([["Name: " + FORM_BLANK], true]);
    expect(saved(empty)).toBe(p(t("Name: "), text(t(FORM_BLANK))));
    expect(lines(run(doc, keepingFormField(deleteBackward()), at(doc, 0, 9)))).toEqual(["Name: Ad"]);
    expect(lines(run(empty, setSdtContent(id, "B"), at(empty, 0, 6)))).toEqual(["Name: B"]);
  });

  it("goes on in a new paragraph with Enter: in the text of a field, and after it", () => {
    const enter = (doc: Document, offset: number): Document => run(doc, splitAtFormField(doc, at(doc, 0, offset))!, at(doc, 0, offset));
    const divided = enter(open(p(text(t("Ada Bell")))), 3);
    const [first, second] = [lines(divided), saved(divided)];
    expect(first).toEqual(["Ada", " Bell"]);
    expect(second.match(/FORMTEXT/g)).toHaveLength(1);
    const after = enter(open(p(t("Name: "), text(t(FORM_BLANK)))), 6);
    expect(saved(run(after, insertText("next"), at(after, 1, 0)))).toBe(p(t("Name: "), text(t(FORM_BLANK))) + p(t("next")));
    const below = enter(open(p(box("a"))), 1);
    expect(saved(run(below, insertText("next"), at(below, 1, 0)))).toBe(p(box("a")) + p(t("next")));
  });
});

describe("a click in a form", () => {
  it("ticks a box, and beside it only places the caret", () => {
    const doc = open(p(t("Yes "), box("a")));
    const tree = createLayoutEngine().layout(doc);
    const [on] = selectionRects(tree, { anchor: at(doc, 0, 4), focus: at(doc, 0, 5) });
    const done: Command[] = [];
    const popup = createSdtPopup({ container: {} as never, caretToContainer: () => null, getDoc: () => doc, getTree: () => tree, scope: () => undefined, dispatch: (c: Command) => void done.push(c), focusProxy: () => {} } as never);
    const press = (x: number, y = on!.y + on!.height / 2): boolean => popup.handlePress(at(doc, 0, 5), { pageIndex: on!.pageIndex, x, y });
    expect([press(on!.x + on!.width / 2), done.length]).toEqual([true, 1]);
    expect([press(on!.x + on!.width + 60), press(on!.x + 3, on!.y + 200), done.length]).toEqual([false, false, 1]);
    expect(lines(run(doc, done[0]!, at(doc, 0, 0)))).toEqual(["Yes \u2612"]);
  });
});

describe("a list of a form", () => {
  const listOf = (names: string[], state = ""): string => field("FORMDROPDOWN", data("List", `<w:ddList>${state}${names.map((n) => `<w:listEntry w:val="${n}"/>`).join("")}</w:ddList>`));
  const days = Array.from({ length: 31 }, (_, i) => String(i + 1));
  const chosen = (n: number): string => (n ? `<w:result w:val="${n}"/>` : "");
  const ann = { id: "ann", firstName: "Ann", lastName: "" };

  it("can have entries that begin with each other", () => {
    const doc = open(p(listOf(days)));
    const [id] = forms(doc)[0]!;
    days.forEach((day, n) => {
      const now = run(doc, setSdtContent(id, day), at(doc, 0, 0));
      expect(saved(now), day).toBe(p(listOf(days, chosen(n))));
      expect(writeDocx(now).warnings, day).toEqual([]);
    });
  });

  it("has both choices while the new one is suggested, whatever they begin with", async () => {
    for (const [from, to] of [[0, 10], [10, 0], [0, 1], [1, 11], [21, 1], [10, 20]] as const) {
      const doc = open(p(t("Day "), listOf(days, chosen(from)), t(".")));
      const edit = setSdtContent(forms(doc)[0]![0], days[to]!)({ doc, selection: { anchor: at(doc, 0, 0), focus: at(doc, 0, 0) } } as never)!;
      const { core, reviewOps } = intercept(edit, emptyReview("d"), doc, ann, 1)!;
      const review = reviewOps.reduce((r, op) => applyReviewOp(r, op).layer, emptyReview("d"));
      const { bytes, warnings } = await runExport(applyOps(doc, core.ops), "docx", {}, undefined, undefined, review);
      expect(warnings).toEqual([]);
      const said = (how: "accept" | "reject"): string[] => lines(runImport(settle(bytes, how)).doc);
      expect([said("reject"), said("accept")], `${days[from]} to ${days[to]}`).toEqual([[`Day ${days[from]}.`], [`Day ${days[to]}.`]]);
      expect((xmlOf(settle(bytes, "accept")).match(/<w:ffData>/g) ?? []).length).toBe(1);
    }
  });

  it.each([["31", 0, 1], ["31", 1, 2], ["11", 0, 1], ["31", 0, 2]] as const)("stays one with a comment or another look on a part of its choice: %s from %i to %i", async (day, from, to) => {
    const doc = open(p(t("Day "), listOf(days, chosen(days.indexOf(day))), t(".")));
    const range = { start: at(doc, 0, 4 + from), end: at(doc, 0, 4 + to) };
    const comment = { ...emptyReview("d"), threads: [{ id: "t", anchor: range, status: "open" as const, comments: [{ id: "c", author: ann, body: [{ text: "Sure?", style: [...paragraphsOf(doc)][0]!.runs[0]!.style }], createdAt: 1 }] }] };
    const edit = toggleCharStyle("bold")({ doc, selection: { anchor: range.start, focus: range.end } } as never)!;
    const { core, reviewOps } = intercept(edit, emptyReview("d"), doc, ann, 1)!;
    const bold = reviewOps.reduce((r, op) => applyReviewOp(r, op).layer, emptyReview("d"));
    expect(bold.suggestions.map((s) => s.kind)).toEqual(["format"]);
    for (const [now, review] of [[doc, comment], [applyOps(doc, core.ops), bold]] as const) {
      const { bytes, warnings } = await runExport(now, "docx", {}, undefined, undefined, review);
      expect(warnings.filter((x) => x.code === "form-field-text")).toEqual([]);
      expect(xmlOf(bytes).match(/<w:ffData>/g)).toHaveLength(1);
      for (const how of ["accept", "reject"] as const) expect(lines(runImport(settle(bytes, how)).doc)).toEqual([`Day ${day}.`]);
      if (review === comment) expect(runReviewedImport(bytes, undefined, { tracked: true }).review!.threads).toHaveLength(1);
    }
  });

  it("is written in no time, whatever a stranger has put in it", () => {
    const a = (n: number): string => "a".repeat(n);
    for (const names of [["a", "aa", "aaa"], Array.from({ length: 400 }, (_, i) => a(i + 1))]) {
      const doc = open(p(listOf(names)));
      const { style } = [...paragraphsOf(doc)][0]!.runs[0]!;
      for (const more of [`${a(60)}b`, `${a(5000)}b`]) {
        const now = applyOps(doc, [{ type: "insertRuns", at: at(doc, 0, 1), runs: [{ text: more, style }] }]);
        const began = performance.now();
        expect(writeDocx(now).warnings.map((x) => x.code)).toEqual(["form-field-text"]);
        expect(performance.now() - began).toBeLessThan(2000);
      }
    }
  });

  it("without entries stays one", () => {
    const body = p(t("A "), field("FORMDROPDOWN", data("List", "<w:ddList/>")), t("."));
    const doc = open(body);
    expect(saved(doc)).toBe(body);
    expect(writeDocx(doc).warnings).toEqual([]);
  });
});

describe("two people at one field at the same moment", () => {
  /** What both leave: each has taken out what was there, and put in their own. */
  const both = (body: string, first: string, second: string): Document => {
    const doc = open(body);
    const { id, runs } = [...paragraphsOf(doc)][0]!;
    const { text: old, style } = runs[0]!;
    return applyOps(doc, [{ type: "insertRuns", at: { blockId: id, offset: 0 }, runs: [{ text: first + second, style }] }, { type: "deleteRange", blockId: id, start: first.length + second.length, end: first.length + second.length + old.length }]);
  };
  it("leave one box, as the last one says", () => {
    expect(saved(both(p(box("a")), "\u2612", "\u2612"))).toBe(p(box("a", "<w:checked/>")));
    expect(saved(both(p(box("a", "<w:checked/>")), "\u2612", "\u2610"))).toBe(p(box("a", `<w:checked w:val="0"/>`)));
  });
  it("leave one choice, the last one", () => {
    expect(saved(both(p(list()), "Red", "Blue"))).toBe(p(list(`<w:result w:val="1"/>`)));
    expect(saved(both(p(list()), "Blue", "Blue"))).toBe(p(list(`<w:result w:val="1"/>`)));
  });
});

describe("tracked changes in a form", () => {
  const ann = { id: "ann", firstName: "Ann", lastName: "" };
  const body = p(t("Dear "), box("a"), t(" sir, "), text(t("Ada Bell")), t(" of "), list(), t(" writes."));
  const doc = open(body);
  const [, , choice] = forms(doc).map(([id]) => id);
  const [box1] = forms(doc)[0]!;
  const line = lines(doc)[0]!;
  const place = (s: string, more = 0): DocPosition => at(doc, 0, line.indexOf(s) + more);
  const cases: Record<string, [command: Command, from: DocPosition, to?: DocPosition]> = {
    "text beside them": [insertText("Madam or "), place("sir")],
    "text right after a box": [insertText("X"), place("\u2610", 1)],
    "text within a text field": [insertText("M. "), place("Bell")],
    "a word of a text field": [deleteBackward(), place("Ada"), place("Bell")],
    "a box": [deleteBackward(), place("\u2610"), place("\u2610", 1)],
    "a whole text field": [deleteBackward(), place("Ada"), place("Bell", 4)],
    "everything": [deleteBackward(), place("Dear"), place(".", 1)],
    "a box ticked": [toggleSdtCheckbox(box1), place("Dear")],
    "another choice": [setSdtContent(choice!, "Blue"), place("Dear")],
  };
  for (const [what, [command, from, to = from]] of Object.entries(cases)) {
    it(`are Word's own, and leave the fields whole: ${what}`, async () => {
      const edit = command({ doc, selection: { anchor: from, focus: to } } as never)!;
      const { core, reviewOps } = intercept(edit, emptyReview("d"), doc, ann, 1)!;
      const review = reviewOps.reduce((r, op) => applyReviewOp(r, op).layer, emptyReview("d"));
      const { bytes, warnings } = await runExport(applyOps(doc, core.ops), "docx", {}, undefined, undefined, review);
      expect(warnings).toEqual([]);
      expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toMatch(/<w:(ins|del) /);
      const together = (xml: string): string => xml.replace(/<\/w:t><\/w:r><w:r><w:t(?: xml:space="preserve")?>/g, "").replace(/ xml:space="preserve"/g, "").replace(/<w:p><\/w:p>/g, "<w:p/>");
      expect(together(xmlOf(settle(bytes, "reject")))).toBe(together(body));
      expect(together(xmlOf(settle(bytes, "accept")))).toBe(together(saved(applyOps(doc, edit.ops))));
    });
  }
  it("move a paragraph with its fields", async () => {
    const body = p(t("One")) + p(t("Name "), text(t("Ada"))) + p(t("Box "), box("a", "<w:checked/>"), t(" of "), list(`<w:result w:val="1"/>`)) + p(t("Last"));
    const doc = open(body);
    const [one, , three] = doc.blocks;
    // The third paragraph goes in front of the first.
    const move = reorderPageGroupCmd(three!.id, three!.id, one!.id)({ doc, selection: null } as never)!;
    const { core, reviewOps } = intercept(move, emptyReview("d"), doc, ann, 1)!;
    let [now, review] = [doc, emptyReview("d")];
    for (const op of core.ops) { const next = applyEdit(now, op); [now, review] = [next.doc, rebaseReview(review, next.mapPosition)]; }
    review = reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, review);
    const out = await runExport(now, "docx", {}, undefined, undefined, review);
    expect(out.warnings).toEqual([]);
    const [before, moved] = [["One", "Name Ada", "Box \u2612 of Blue", "Last"], ["Box \u2612 of Blue", "One", "Name Ada", "Last"]];
    const again = runReviewedImport(out.bytes, undefined, { tracked: true });
    for (const [how, said] of [["accept", moved], ["reject", before]] as const) {
      // As Word settles it, and as we do ourselves after opening it again.
      const word = runImport(settle(out.bytes, how)).doc;
      const ours = bakeReview(again.doc, again.review!, how);
      expect([lines(word), lines(ours)], how).toEqual([said, said]);
      expect([forms(word).length, (xmlOf(settle(out.bytes, how)).match(/<w:ffData>/g) ?? []).length, (saved(ours).match(/<w:ffData>/g) ?? []).length], how).toEqual([3, 3, 3]);
    }
  });

  it("read from a file, are changes of what the fields say, and are written again", async () => {
    const by = `w:id="7" w:author="Ann" w:date="2026-03-01T10:00:00Z"`;
    const del = (inner: string): string => `<w:del ${by}>${inner.replace(/w:t(?=[ >])/g, "w:delText").replace(/w:instrText/g, "w:delInstrText")}</w:del>`;
    const ins = (inner: string): string => `<w:ins ${by}>${inner}</w:ins>`;
    const tracked = p(t("A "), del(box("old", "<w:checked/>")), ins(box("new")), t(" b "), begin(data("Text", "<w:textInput/>")), code("FORMTEXT"), SEPARATE, t("Ada "), ins(t("M. ")), t("Bell"), END);
    const file = makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(tracked) });
    const { doc: shown, review } = runReviewedImport(file, undefined, { tracked: true });
    expect(lines(shown)).toEqual(["A \u2612\u2610 b Ada M. Bell"]);
    expect(review!.suggestions.map((s) => s.kind).sort()).toEqual(["delete", "insert", "insert"]);
    const { bytes, warnings } = await runExport(shown, "docx", {}, undefined, undefined, review);
    expect(warnings).toEqual([]);
    const plain = (xml: string): string => xml.replace(/ (w:(id|date|author)="[^"]*"|w16du:dateUtc="[^"]*"|xml:space="preserve")/g, "");
    expect(plain(xmlOf(bytes))).toBe(plain(tracked));
  });
});
