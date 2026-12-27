// Typing over a selection that ends or begins at a reference, a page field, the mark of a note or
// another object of its own: every letter stays, where it was typed, and the object as it was.
import { describe, expect, it } from "vitest";
import {
  applyOps, bakeReview, blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, DocumentEditor, paragraphsOf, resolveReferences, styleInPlaceOf, textOfRuns,
  type CharStyle, type DocSelection, type Document, type FieldDef, type FieldSpec, type Paragraph,
} from "@cw/shared";
import { Suggesting } from "../review/test-suggesting";
import { deleteToType, insertText } from "./commands";
import type { Command } from "./state";

type Piece = string | [string, Partial<CharStyle>];
const p = (id: string, ...pieces: Piece[]): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: DEFAULT_PARA_STYLE,
  runs: pieces.map((t) => ({ text: typeof t === "string" ? t : t[0], style: { ...DEFAULT_CHAR_STYLE, ...(typeof t === "string" ? {} : t[1]) } })),
});
const field = (id: string, spec: FieldSpec | undefined, instruction: string): FieldDef => ({ id, name: "", kind: "builtin", instruction, ...(spec ? { spec } : {}) }) as FieldDef;
const FIELDS: Record<string, FieldDef> = {
  ref: field("ref", { type: "REF", bookmark: "target" } as FieldSpec, " REF target "),
  page: field("page", { type: "PAGE" } as FieldSpec, " PAGE "),
  merge: field("merge", undefined, " MERGEFIELD Name "),
  zotero: field("zotero", undefined, " ADDIN ZOTERO_ITEM CSL_CITATION {} "),
};
const OBJECTS: [string, Piece][] = [
  ["cross-reference", ["Table 2", { fieldId: "ref" }]],
  ["page field", ["7", { fieldId: "page" }]],
  ["merge field", ["«Name»", { fieldId: "merge" }]],
  ["citation of Zotero", ["(Doe)", { fieldId: "zotero" }]],
  ["mark of a footnote", ["1", { footnoteRef: "n", verticalAlign: "super" }]],
  ["mark of an endnote", ["1", { endnoteRef: "e", verticalAlign: "super" }]],
  ["formula", ["\ufffc", { equation: { root: { type: "row", children: [] } } } as unknown as Partial<CharStyle>]],
  ["symbol", ["\uf0e0", { symbol: { font: "Wingdings", char: "F0E0" } } as unknown as Partial<CharStyle>]],
];
/** Another one of its kind. */
const another = ([text, style]: [string, Partial<CharStyle>]): Piece => [text, { ...style, ...(style.fieldId ? { fieldId: `${style.fieldId}2` } : {}), ...(style.footnoteRef ? { footnoteRef: "n2" } : {}), ...(style.endnoteRef ? { endnoteRef: "e2" } : {}) }];
const PLACES: Record<string, (x: Paragraph) => Partial<Document>> = {
  "the text": (x) => ({ blocks: [x, p("end", "End")] }),
  "a cell": (x) => ({ blocks: [{ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [x] }] }] }, p("end", "End")] }) as Partial<Document>,
  "a note": (x) => ({ blocks: [p("a", "A", ["1", { footnoteRef: "own", verticalAlign: "super" }]), p("end", "End")], footnotes: { own: [x] } }),
  "a header": (x) => ({ blocks: [p("end", "End")], section: { ...blankDocument().section, header: [x] } }),
};
const documentWith = (x: Paragraph, where = "the text"): Document => {
  const made = PLACES[where]!(x);
  return {
    ...blankDocument(), fields: { ...FIELDS, ...Object.fromEntries(Object.values(FIELDS).map((f) => [`${f.id}2`, { ...f, id: `${f.id}2` }])) }, bookmarks: { target: { start: { blockId: "caption", offset: 0 }, end: { blockId: "caption", offset: 7 } } },
    ...made, footnotes: { n: [p("n1", "Note")], n2: [p("n3", "Note")], ...made.footnotes }, endnotes: { e: [p("e1", "Note")], e2: [p("e3", "Note")] },
    blocks: [...made.blocks!, p("caption", "Table 2: Sleep")],
  };
};
const over = (blockId: string, from: number, to: number): DocSelection => ({ anchor: { blockId, offset: from }, focus: { blockId, offset: to } });
const read = (doc: Document, id = "x"): string => textOfRuns(paragraphsOf(resolveReferences(doc).doc).find((b) => b.id === id)!.runs);
/** The object with its own style, which it has to keep. */
const objectIn = (doc: Document, [text, style]: [string, Partial<CharStyle>]): string =>
  paragraphsOf(doc).find((b) => b.id === "x")!.runs.filter((r) => Object.keys(style).some((k) => k !== "verticalAlign" && r.style[k as keyof CharStyle] !== undefined)).map((r) => r.text).join("") || `no ${text}`;

class Plain extends Suggesting {
  override run(command: Command): boolean {
    const t = command({ doc: this.doc, selection: this.selection } as Parameters<Command>[0]);
    if (!t) return false;
    this.apply(t.ops);
    this.doc = resolveReferences(this.doc).doc; // as the editor does after each edit
    if (t.selectionAfter) this.selection = t.selectionAfter;
    return true;
  }
}
const type = (e: Suggesting): void => { for (const c of "Sleep") e.run(insertText(c)); };
const compose = (e: Suggesting): void => { e.run(deleteToType()); e.run(insertText("Sleep")); };

describe.each(OBJECTS)("beside a %s", (_name, object) => {
  const [text] = object as [string, Partial<CharStyle>];
  const isNote = /note$/.test(_name); // has none in a note or a header
  describe.each(Object.keys(PLACES).slice(0, isNote ? 2 : 4))("in %s", (where) => {
    describe.each([["typed", type], ["composed", compose]] as const)("%s", (_how, write) => {
      const cases: [string, Paragraph, DocSelection, string][] = [
        ["at the start, up to it", p("x", "words ", object, " end"), over("x", 0, 6), `Sleep${text} end`],
        ["further on, up to it", p("x", "The words ", object, " end"), over("x", 4, 10), `The Sleep${text} end`],
        ["right behind it", p("x", "The ", object, " words end"), over("x", 4 + text.length, 10 + text.length), `The ${text}Sleep end`],
        ["right behind it, to the end", p("x", object, " words"), over("x", text.length, 6 + text.length), `${text}Sleep`],
        ["backwards", p("x", "words ", object, " end"), over("x", 6, 0), `Sleep${text} end`],
        ["between two", p("x", object, " words ", another(object as [string, Partial<CharStyle>])), over("x", text.length, 7 + text.length), `${text}Sleep${text}`],
      ];
      it.each(cases)("%s", (_c, x, selection, expected) => {
        const plain = new Plain(documentWith(x, where));
        plain.selection = selection;
        write(plain);
        expect(read(plain.doc)).toBe(expected);
        expect(objectIn(plain.doc, object as [string, Partial<CharStyle>])).toBe(_c === "between two" ? text + text : text);

        const suggesting = new Suggesting(documentWith(x, where));
        suggesting.selection = selection;
        write(suggesting);
        expect(read(bakeReview(suggesting.doc, suggesting.review, "accept"))).toBe(expected);
        expect(read(bakeReview(suggesting.doc, suggesting.review, "reject"))).toBe(textOfRuns(x.runs));
      });
    });
  });

  it("over several paragraphs, up to it", () => {
    const doc = documentWith(p("x", "words"));
    doc.blocks.splice(1, 0, p("y", "more ", object, " end"));
    const e = new Plain(doc);
    e.selection = { anchor: { blockId: "x", offset: 0 }, focus: { blockId: "y", offset: 5 } };
    type(e);
    expect(read(e.doc)).toBe(`Sleep${text} end`);
  });

  it("with the interface for programs", () => {
    const e = new DocumentEditor(documentWith(p("x", "words ", object, " end")));
    e.replaceText("x", 0, 6, "Sleep");
    expect(read(e.doc)).toBe(`Sleep${text} end`);
    const behind = new DocumentEditor(documentWith(p("x", object, " words end")));
    behind.replaceText("x", text.length, text.length + 6, "Sleep");
    expect(read(behind.doc)).toBe(`${text}Sleep end`);
    expect(objectIn(behind.doc, object as [string, Partial<CharStyle>])).toBe(text);
  });
});

it("gives a style along only where there is a field", () => {
  expect(styleInPlaceOf(p("x", "words ", "more").runs, 0, 6)).toBeUndefined();
  const { runs } = p("x", "words ", ["Table 2", { fieldId: "ref" }]);
  expect(styleInPlaceOf(runs, 0, 6)).toEqual(DEFAULT_CHAR_STYLE);
  const doc = applyOps(documentWith(p("x", "words end")), insertText("Sleep")({ doc: documentWith(p("x", "words end")), selection: over("x", 0, 5) })!.ops);
  expect(read(doc)).toBe("Sleep end");
});
