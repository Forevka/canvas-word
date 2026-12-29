// Reads the comments and tracked changes of a Word document into the review layer. The
// importer itself knows nothing of either (docs/REVIEW.md §7), and doesn't have to:
//
//  1. Rewrite document.xml, and the headers, footers and notes, so that they have no review
//     markup left. Everything inserted and everything deleted becomes ordinary text, and a
//     bookmark is put around each piece.
//  2. Import that. The importer resolves bookmarks to exact positions in the model.
//  3. Turn those bookmarks into suggestions and comment threads.
//
// Changes of structure (a paragraph break or a table row that came or went) work the same
// way with a bookmark at the spot. The suggestion for one holds the operation and its
// inverse, taken from really applying it, as when somebody makes the change in the editor.
import {
  applyEdit, applyOp, BAND_CONTAINERS, besideRow, completeOp, containerOf, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, fileAuthor, freshId, isForeignField, layoutChanges, lineOpFor, locateParagraph, rebaseReview, renumberedNotes, settleAll, soundDocument, soundReview, textOfRuns, wireOps,
  type Block, type CharStyle, type Comment, type CommentThread, type DocPosition, type Document, type Op, type Paragraph, type ParaStyle, type ReviewLayer, type Run, type SectionPatch, type ShapeBlock, type Suggestion, type TableBlock, type UserInfo,
} from "@cw/shared";
import { WENT } from "../../import/docx/documentParser";
import { runImport as importPlain } from "../../import/docx/pipeline";
import { findByType, parseRelationships, relsPartFor } from "../../import/docx/relationships";
import { findMainDocumentPart } from "../../import/docx/contentTypes";
import { heapFor } from "../../import/docx/xml";
import { MAX_HEAP, openArchive, type Archive } from "../../import/docx/zip";
import { ImportError, type ImportPhase, type ImportResult, type RunImportOpts } from "../../import/docx/types";
import { type Accepted, acceptedWarning, allAcceptedWarning, type AcceptedPlace } from "./accepted";
import { lists, storiesOf, withStories } from "./stories";
import { attrOf, child, elsOf, find, freePrefix, has, isEl, make, parsePart, without, writePart, type XmlChild, type XmlEl } from "./xml";

export interface ReviewedImportOpts extends RunImportOpts {
  /** Keep tracked changes as suggestions, and comments, and return them as `review`. The
   *  document then contains the deleted text too, so it needs the review layer. Otherwise
   *  changes are accepted and comments left out, with a warning. */
  tracked?: boolean;
}

/** Without looking closer: does this part have anything for us? */
const REVIEWED = /<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge|commentReference|commentRangeStart)\b/;

/** Each tracked change in a part, to count them. */
const CHANGES = /<w:(?:ins|del|moveFrom|moveTo|\w+Change|cellIns|cellDel|cellMerge)\b/g;

type Progress = (phase: ImportPhase, pct: number) => void;
type Warn = (code: string, message: string, accepted?: Accepted) => void;

/** The importer, for documents that may have been reviewed. */
export function runImport(bytes: Uint8Array, onProgress?: Progress, opts: ReviewedImportOpts = {}): ImportResult {
  try {
    return reviewed(bytes, onProgress, opts);
  } catch (e) {
    if (e instanceof ImportError) throw e; // the file itself is damaged or too large
    console.error("The tracked changes of this file can't be read, so it opens with them accepted.", e); // a fault of ours
    return unreviewed(bytes, onProgress, opts);
  }
}

const noReview = (): ReviewLayer => ({ docId: "local", baseVersion: 0, suggestions: [], threads: [] });

/** For when we fail at the tracked changes of a file: it opens all the same, as if they had been accepted.
 *  The importer leaves deleted text out by itself, and here deleted rows and paragraph breaks go too. */
function unreviewed(bytes: Uint8Array, onProgress: Progress | undefined, { tracked, ...rest }: ReviewedImportOpts): ImportResult {
  const withoutRows = (n: XmlEl): void => {
    n.children = n.children.filter((c) => !isEl(c) || c.tagName !== "w:tr" || !child(child(c, "w:trPr"), "w:del"));
    for (const c of elsOf(n)) withoutRows(c);
    n.children = n.children.filter((c) => !isEl(c) || c.tagName !== "w:tbl" || has(c, "w:tr"));
    if (has(n, "w:p")) n.children = joined(n.children);
  };
  let comments = false;
  const changes = new Map<string, number>(); // by part: one that several sections have is read several times
  const rewrite = (name: string, text: string): string => {
    if (!REVIEWED.test(text)) return text;
    changes.set(name, text.match(CHANGES)?.length ?? 0);
    comments ||= /<w:comment(?:Reference|RangeStart)\b/.test(text);
    const root = parsePart(text, name);
    withoutRows(root);
    return writePart(root);
  };
  const result = importPlain(bytes, onProgress, { ...rest, rewrite });
  const count = [...changes.values()].reduce((a, b) => a + b, 0);
  const said = tracked && count > 0 ? [allAcceptedWarning(count, comments)] : [ACCEPTED, ...(comments ? [NO_COMMENTS] : [])].map(([code, message]) => ({ code, message }));
  return { ...result, warnings: [...result.warnings, ...said], ...(tracked ? { review: noReview() } : {}) };
}

/** Paragraphs without the breaks that were removed: what is in one goes on in the next. It stays one
 *  where none follows, if it has something or ends a section, or a cell or text box with it. */
function joined(nodes: XmlChild[]): XmlChild[] {
  const isLeft = (c: XmlChild): boolean => isEl(c) && !ASIDE.includes(c.tagName) && !/^w:(?:del|moveFrom|moveFromRange\w+|moveToRange\w+)$/.test(c.tagName) && (!["w:ins", "w:moveTo"].includes(c.tagName) || c.children.some(isLeft));
  const out: XmlChild[] = [];
  let open: XmlEl[] = [];
  const content = (): XmlChild[] => open.flatMap((p) => p.children.filter((c) => !isEl(c) || c.tagName !== "w:pPr"));
  const flush = (ends: boolean): void => {
    const last = open.at(-1);
    if (last) out.push(...(ends || content().some(isLeft) ? [{ ...last, children: [...last.children.filter((c) => isEl(c) && c.tagName === "w:pPr"), ...content()] }] : content().filter((c) => isEl(c) && /^w:bookmark/.test(c.tagName))));
    open = [];
  };
  for (const c of nodes) {
    if (!isEl(c) || (open.length > 0 && ASIDE.includes(c.tagName))) { out.push(c); continue; }
    if (c.tagName !== "w:p") {
      if (c.tagName !== "w:sectPr") flush(false);
      else flush(!out.some((x) => isEl(x) && x.tagName === "w:p"));
      out.push(c);
      continue;
    }
    const pPr = child(c, "w:pPr");
    const mark = child(pPr, "w:rPr");
    if ((child(mark, "w:del") ?? child(mark, "w:moveFrom")) && !child(pPr, "w:sectPr")) { open.push(c); continue; }
    c.children = [...(pPr ? [pPr] : []), ...content(), ...c.children.filter((x) => x !== pPr)];
    open = [];
    out.push(c);
  }
  flush(true);
  return out;
}

function reviewed(bytes: Uint8Array, onProgress: Progress | undefined, opts: ReviewedImportOpts): ImportResult {
  const { tracked = false, ...rest } = opts;
  const archive = openArchive(bytes, rest.limits);
  const types = archive.text("[Content_Types].xml");
  const part = (types !== undefined ? findMainDocumentPart(types) : undefined) ?? "word/document.xml";
  const xml = archive.text(part);
  const warnings = new Map<string, string>();
  const accepted = new Map<string, AcceptedPlace>();
  const warn: Warn = (code, message, change) => {
    warnings.set(code, message);
    // The first is where it is; what else would have been wrong with it doesn't matter then.
    if (change && !accepted.has(change[1])) accepted.set(change[1], change[0]);
  };
  // The headers, footers and notes with something in them.
  const others = new Map(archive.names().filter((name) => name !== part && /^word\/(header|footer|footnotes|endnotes)\w*\.xml$/.test(name)).flatMap((name) => {
    const text = archive.text(name) ?? "";
    return REVIEWED.test(text) ? [[name, text] as const] : [];
  }));
  if (xml === undefined || (others.size === 0 && !REVIEWED.test(xml))) {
    const result = importPlain(bytes, onProgress, rest);
    return { ...result, warnings: [...result.warnings, ...listed(warnings)], ...(tracked ? { review: noReview() } : {}) };
  }

  const root = parsePart(xml, part);
  // Our bookmarks have names and ids that are nowhere in the file, headers and notes included.
  const parts = archive.names().filter((name) => /^word\/[^/]*\.xml$/.test(name)).map((name) => archive.text(name) ?? "");
  const prefix = freePrefix((p) => [xml, ...parts].some((text) => text.includes(p)));
  // How something looked is asked in the body, for all parts. So these are gone through before it, and
  // once more when the importer reads one: it does that each time a section has it, and not at all if none does.
  const probes: Probes = new Map();
  const other = (text: string, name: string, rewriter: Rewriter): XmlEl => {
    const story = parsePart(text, name);
    rewriter.stories(story, name);
    return story;
  };
  for (const [name, text] of others) other(text, name, new Rewriter(warn, prefix, probes));
  const rewriter = new Rewriter(warn, prefix, probes);
  const marks = rewriter.document(root, part);
  // What is read here stays in memory while the importer reads it once more.
  const limits = { ...rest.limits, heap: (rest.limits?.heap ?? MAX_HEAP) - [xml, ...others.values()].reduce((n, text) => n + heapFor(text), 0) };
  const rewrite = (name: string, text: string): string => (name === part ? writePart(root) : others.has(name) ? writePart(other(text, name, rewriter)) : text);
  const result = importPlain(bytes, onProgress, { ...rest, limits, rewrite });
  const { doc, review } = build(result.doc, marks, prefix, readComments(archive, part), warn, tracked);
  if (tracked) return { ...result, doc, review, warnings: [...result.warnings, ...listed(warnings), ...acceptedWarning(accepted)] };

  if (review.suggestions.length > 0) warn(...ACCEPTED);
  if (review.threads.length > 0) warn(...NO_COMMENTS);
  return { ...result, doc: settleAll(soundDocument(doc), soundReview(review), "accept").doc, warnings: [...result.warnings, ...listed(warnings)] };
}
const listed = (w: Map<string, string>): ImportResult["warnings"] => [...w].map(([code, message]) => ({ code, message }));

// ---- 1. rewriting --------------------------------------------------------------------------

/** "next…": about what comes after the paragraph it is in, which is only there to hold it. */
type Kind = "ins" | "del" | "format" | "comment" | "joinIns" | "joinDel" | "rowIns" | "rowDel" | "tableIns" | "tableDel" | "nextIns" | "nextDel" | "paraFormat" | "columnIns" | "columnDel";
interface Mark {
  kind: Kind;
  author: UserInfo;
  at: number;
  /** For a comment, Word's id of it. For formatting, which probes show before and after. A probe
   *  of a paragraph's format is "was" and the number of the mark that is about it. */
  ref?: string;
  /** What is one change with others: the look of a paragraph and of its text. */
  group?: string;
  /** The file says itself that this look changed, and not only the style of its paragraph. */
  said?: boolean;
  /** Which change it is, however often its part is read. */
  key?: string;
}

const YEAR_10000 = Date.UTC(10_000, 0);
/** Word writes the time of day where somebody was as `w:date`, and only newer ones say besides what that was in UTC.
 *  Programs that don't know put the day there from which they count, in 1970 or long before that. */
const timeOf = (date: string | undefined, utc?: string): number => {
  for (const said of [utc && (/(?:Z|[+-]\d\d:\d\d)$/.test(utc) ? utc : `${utc}Z`), date]) {
    const t = said ? Date.parse(said) : NaN;
    if (t > 0 && t < YEAR_10000) return t;
  }
  return 0;
};
const timeOfChange = (by: XmlEl | undefined): number => timeOf(attrOf(by, "w:date"), attrOf(by, "w16du:dateUtc"));
const DRAWINGS = ["w:drawing", "w:pict", "w:object", "mc:AlternateContent"];
/** An object of another program stands in its line like text, and can be tracked like it. */
const isEmbedded = (n: XmlEl): boolean => n.tagName === "w:object" && has(n, "o:OLEObject");
const isPicture = (n: XmlEl): boolean => DRAWINGS.includes(n.tagName) && !isEmbedded(n);
const hasPicture = (n: XmlEl): boolean => elsOf(n).some((c) => isPicture(c) || (!isEmbedded(c) && hasPicture(c)));
const ACCEPTED = ["tracked-changes", "Tracked changes were accepted."] as const;
const NO_COMMENTS = ["comments", "Comments were left out."] as const;
const OUTSIDE = ["review-outside-body", "Tracked changes in headers and footers of earlier sections, in tables within tables, in tables within text boxes, and in text boxes in tables or groups were accepted."] as const;

/** What the importer makes a block of its own from, when a paragraph has nothing else. */
const isObject = (n: XmlEl): boolean => {
  if (n.tagName === "m:oMathPara") return true;
  const inside = n.tagName === "w:r" ? elsOf(n).filter((c) => c.tagName !== "w:rPr") : [];
  return inside.length === 1 && isPicture(inside[0]!);
};
/** Word says in every piece of an equation that it came or went; a file can also have that around
 *  some. One that did so as a whole gets that around it, like text. Of others only what they are now
 *  is left, and `partly` is called. */
function wholeEquations(n: XmlEl, partly: () => void): void {
  const [CAME, WENT] = [["w:ins", "w:moveTo"], ["w:del", "w:moveFrom"]];
  const isChange = (c: XmlChild): c is XmlEl => isEl(c) && (CAME!.includes(c.tagName) || WENT!.includes(c.tagName));
  const changeIn = (r: XmlEl, tags: string[]): XmlEl | undefined => {
    for (const c of elsOf(r)) {
      const found = isChange(c) ? (tags.includes(c.tagName) ? c : changeIn(c, tags)) : undefined;
      if (found) return found;
    }
    return undefined;
  };
  type Piece = { r: XmlEl; around: XmlEl[] };
  const piecesOf = (e: XmlEl, around: XmlEl[] = []): Piece[] =>
    elsOf(e).flatMap((c) => (c.tagName === "m:r" ? [{ r: c, around }] : piecesOf(c, isChange(c) ? [...around, c] : around)));
  const changeOf = ({ r, around }: Piece, tags: string[]): XmlEl | undefined => around.find((c) => tags.includes(c.tagName)) ?? changeIn(r, tags);
  const went = (c: XmlEl): boolean => (c.tagName === "m:r" ? !!changeIn(c, WENT!) : WENT!.includes(c.tagName) && piecesOf(c).length > 0);
  /** Without what says so, and without what is `gone`. */
  const bare = (e: XmlEl, gone: (c: XmlEl) => boolean): void => {
    const left = (nodes: XmlChild[]): XmlChild[] => nodes.flatMap((c) => (!isEl(c) ? [c] : gone(c) ? [] : isChange(c) ? left(c.children) : [c]));
    e.children = left(e.children);
    for (const c of elsOf(e)) bare(c, gone);
  };
  n.children = n.children.map((c) => {
    if (!isEl(c)) return c;
    if (c.tagName !== "m:oMath" && c.tagName !== "m:oMathPara") return wholeEquations(c, partly), c;
    const pieces = piecesOf(c);
    const changes = [CAME!, WENT!].map((tags) => pieces.map((x) => changeOf(x, tags)));
    const whole = changes.map((all) => (all.length > 0 && all.every((x) => x) ? all[0] : undefined));
    if (changes.some((all, i) => !whole[i] && all.some((x) => x))) (partly(), bare(c, went));
    else bare(c, () => false);
    return [whole[1], whole[0]].reduce<XmlEl>((inner, by) => (by ? { ...by, children: [inner] } : inner), c);
  });
}
/** To begin a column belongs to the paragraph here, and is a character in Word. */
const isColumnBreak = (change: XmlEl): boolean => {
  const inside = elsOf(change).flatMap((c) => (c.tagName === "w:r" ? elsOf(c).filter((x) => x.tagName !== "w:rPr") : [c]));
  return inside.length === 1 && inside[0]!.tagName === "w:br" && attrOf(inside[0], "w:type") === "column";
};
const isBreak = (n: XmlEl): boolean => n.tagName === "w:br" && ["page", "column"].includes(attrOf(n, "w:type") ?? "");
const hasBreak = (n: XmlEl): boolean => elsOf(n).some((c) => isBreak(c) || (!DRAWINGS.includes(c.tagName) && hasBreak(c)));
const IMAGES = ["review-images", "Images that were added or removed in tracked changes were accepted as they are."] as const;
const BREAKS = ["review-breaks", "Page breaks that were added or removed in tracked changes were accepted as they are."] as const;
const PARAGRAPHS = ["review-paragraph-marks", "Some added or removed paragraph breaks could not be tracked, and were accepted as they are."] as const;
const EQUATIONS = "Tracked changes within equations, and of some that are on a line of their own, were accepted.";
/** What a run can have twice, once deleted and once added, and nothing else changed. */
const TEXT = ["w:t", "w:delText", "w:tab", "w:br", "w:sym", "w:noBreakHyphen", "w:softHyphen"];
const ASIDE = ["w:pPr", "w:bookmarkStart", "w:bookmarkEnd", "w:proofErr", "w:commentRangeStart", "w:commentRangeEnd"];

/** Paragraph and run properties, before and after they changed. */
type Probes = Map<string, Record<"before" | "after", [pPr: XmlEl | undefined, rPr: XmlEl | undefined]>>;

class Rewriter {
  readonly marks: Mark[] = [];
  private readonly ranged = new Set<string>();
  private readonly openComments = new Map<string, number>();
  /** Whether we are in a table row that came or went, and what happens in it is part of that. */
  private row: "came" | "went" | "both" | undefined;
  /** What tells the changes of a part apart: they are gone through in the same order each time. */
  private part = "";
  private nth = 0;
  private readonly key = (): string => `${this.part} ${this.nth++}`;
  /** The same for all that is in one change. */
  private readonly keys = new WeakMap<XmlEl, string>();
  private keyOf(change: XmlEl): string {
    const key = this.keys.get(change) ?? this.key();
    this.keys.set(change, key);
    return key;
  }
  constructor(private readonly warn: Warn, private readonly prefix: string, private readonly probes: Probes) {}

  document(root: XmlEl, part: string): Mark[] {
    [this.part, this.nth] = [part, 0];
    const body = find(root, "w:body");
    if (!body) return this.marks;
    this.story(body);
    // What a run or paragraph looked like before that changed depends on styles and themes, so
    // the importer has to say: it gets a paragraph for each, which build() takes out again.
    const probes = [...this.probes].flatMap(([key, p]) => (["before", "after"] as const).map((which) => {
      const n = this.add({ kind: "format", author: fileAuthor(undefined), at: 0, ref: `${which} ${key}` });
      const [pPr, rPr] = p[which];
      return make("w:p", {}, [...(pPr ? [pPr] : []), this.start(n), make("w:r", {}, [...(rPr ? [rPr] : []), make("w:t", {}, ["x"])]), this.end(n)]);
    }));
    const last = body.children.findIndex((c) => isEl(c) && c.tagName === "w:sectPr");
    body.children.splice(last < 0 ? body.children.length : last, 0, ...probes);
    return this.marks;
  }

  /** A header or footer, or the notes of the document. */
  stories(root: XmlEl, part: string): void {
    [this.part, this.nth] = [part, 0];
    const top = elsOf(root).find((e) => !e.tagName.startsWith("?"));
    if (!top) return;
    for (const story of /notes$/.test(top.tagName) ? elsOf(top) : [top]) this.story(story);
  }
  private story(top: XmlEl): void {
    wholeEquations(top, () => this.warn("review-equations", EQUATIONS, ["equation", this.key()]));
    this.findRanges(top);
    top.children = this.blocks(top.children);
  }
  /** Whether we are in a text box, which here has no tables: of those the text is taken. */
  private inBox = false;
  /** The text boxes in a drawing. Word may have it twice, and the importer takes the first. */
  private textBoxes(n: XmlEl): void {
    for (const c of n.tagName === "mc:AlternateContent" ? [child(n, "mc:Choice") ?? child(n, "mc:Fallback") ?? make("")] : elsOf(n)) {
      if (c.tagName !== "w:txbxContent") { this.textBoxes(c); continue; }
      const { inBox, lone, restyled } = this;
      const fields = this.fields.splice(0);
      Object.assign(this, { inBox: true, restyled: undefined });
      c.children = this.blocks(c.children);
      Object.assign(this, { inBox, lone, restyled });
      this.fields.splice(0, this.fields.length, ...fields);
    }
  }

  private add(m: Mark): number {
    return this.marks.push({ ...m, key: this.key() }) - 1;
  }
  private start = (n: number): XmlEl => make("w:bookmarkStart", { "w:id": this.prefix + n, "w:name": this.prefix + n });
  private end = (n: number): XmlEl => make("w:bookmarkEnd", { "w:id": this.prefix + n });
  private point(kind: Kind, by: XmlEl | undefined): XmlEl[] {
    const n = this.add({ kind, author: fileAuthor(attrOf(by, "w:author")), at: timeOfChange(by) });
    return [this.start(n), this.end(n)];
  }
  private around(kind: Kind, by: XmlEl, content: XmlChild[], ref?: string, group?: string): XmlChild[] {
    const n = this.add({ kind, author: fileAuthor(attrOf(by, "w:author")), at: timeOfChange(by), ...(ref !== undefined ? { ref } : {}), ...(group ? { group } : {}) });
    return [this.start(n), ...content, this.end(n)];
  }

  /** Comments that say where they begin. The others are only a point. */
  private findRanges(n: XmlEl): void {
    for (const c of elsOf(n)) {
      if (c.tagName === "w:commentRangeStart") this.ranged.add(attrOf(c, "w:id") ?? "");
      else this.findRanges(c);
    }
  }

  private commentStart(node: XmlEl): XmlEl[] {
    const id = attrOf(node, "w:id") ?? "";
    const n = this.add({ kind: "comment", author: fileAuthor(undefined), at: 0, ref: id });
    this.openComments.set(id, n);
    return [this.start(n)];
  }
  private commentEnd(node: XmlEl): XmlEl[] {
    const n = this.openComments.get(attrOf(node, "w:id") ?? "");
    return n === undefined ? [] : [this.end(n)];
  }

  /** What stands between paragraphs and inside of them alike. */
  private anywhere(node: XmlEl): XmlChild[] | undefined {
    switch (node.tagName) {
      case "w:commentRangeStart":
        return this.commentStart(node);
      case "w:commentRangeEnd":
        return this.commentEnd(node);
      case "w:moveFromRangeStart": case "w:moveFromRangeEnd": case "w:moveToRangeStart": case "w:moveToRangeEnd":
      case "w:customXmlInsRangeStart": case "w:customXmlInsRangeEnd": case "w:customXmlDelRangeStart": case "w:customXmlDelRangeEnd":
      case "w:customXmlMoveFromRangeStart": case "w:customXmlMoveFromRangeEnd": case "w:customXmlMoveToRangeStart": case "w:customXmlMoveToRangeEnd":
        return [];
    }
    return undefined;
  }

  private blocks(nodes: XmlChild[]): XmlChild[] {
    return nodes.flatMap((node): XmlChild[] => {
      if (!isEl(node)) return [node];
      const common = this.anywhere(node);
      if (common) return common;
      if (node.tagName === "w:p") return [...this.objectOf(node), this.paragraph(node)];
      if (node.tagName === "w:tbl") return partsOf(this.table(node), "w:tr").length > 0 || this.row !== "went" ? [node] : [];
      if (node.tagName === "w:sectPr") this.properties(node, "section");
      else if (node.tagName === "w:sdt" || node.tagName === "w:sdtContent" || node.tagName === "w:customXml" || node.tagName === "w:ins" || node.tagName === "w:moveTo") node.children = this.blocks(node.children);
      return [node];
    });
  }

  private properties(node: XmlEl, what: "section" | "paragraph" | "table"): void {
    const change = { section: ["w:sectPrChange"], paragraph: ["w:pPrChange", "w:numberingChange"], table: ["w:tblPrChange", "w:trPrChange", "w:tcPrChange", "w:tblGridChange", "w:tblPrExChange", "w:cellIns", "w:cellDel", "w:cellMerge"] }[what];
    const changed = elsOf(node).filter((c) => change.includes(c.tagName));
    without(node, ...change);
    for (const _ of changed) this.warn(`review-${what}-format`, { section: "Tracked changes of page settings were accepted.", paragraph: "Tracked changes of paragraph formatting were accepted.", table: "Tracked changes of table formatting and of single cells were accepted." }[what], ["formatting", this.key()]);
  }

  /** A picture, text box or equation that came or went with its paragraph: what says so goes in
   *  front, since it will be no paragraph and has no place for a bookmark. */
  private objectOf(p: XmlEl): XmlEl[] {
    if (this.row) return [];
    const [box, ...others] = elsOf(p).filter((c) => !ASIDE.includes(c.tagName));
    const tags = ([["w:ins", "w:moveTo"], ["w:del", "w:moveFrom"]] as const).find((t) => box && (t as readonly string[]).includes(box.tagName));
    const mark = child(child(p, "w:pPr"), "w:rPr");
    const by = tags && mark && (child(mark, tags[0]) ?? child(mark, tags[1]));
    const inside = box ? elsOf(box) : [];
    if (!by || others.length > 0 || inside.length !== 1 || !isObject(inside[0]!)) return [];
    if (box!.tagName.startsWith("w:move")) this.moved();
    p.children = p.children.flatMap((c) => (c === box ? box.children : [c]));
    without(mark, "w:ins", "w:del", "w:moveFrom", "w:moveTo");
    return [make("w:p", {}, this.point(tags[0] === "w:ins" ? "nextIns" : "nextDel", by))];
  }

  /** In a paragraph with one formula and no text beside it. */
  private lone = false;

  private paragraph(p: XmlEl): XmlEl {
    const pPr = child(p, "w:pPr");
    const style = attrOf(child(pPr, "w:pStyle"), "w:val");
    if (pPr && this.row === "went") this.goBack(pPr, "w:pPrChange", ["w:rPr", "w:sectPr"]);
    const change = this.row && this.row !== "came" ? undefined : child(pPr, "w:pPrChange");
    this.restyled = change && { by: change, style: attrOf(child(child(change, "w:pPr"), "w:pStyle"), "w:val"), group: freshId() };
    if (change) this.rejoin(p);
    this.lone = !has(p, "w:t", "w:delText") && elsOf(p).flatMap((c) => [c, ...elsOf(c)]).filter((c) => c.tagName === "m:oMathPara").length === 1;
    p.children = this.inlines(p.children, style);
    if (!pPr) return p;
    if (change) {
      const look = (from: XmlEl | undefined): XmlEl => make("w:pPr", {}, elsOf(from ?? pPr).filter((c) => !["w:rPr", "w:sectPr", "w:pPrChange"].includes(c.tagName)));
      const key = this.probe({ before: [look(child(change, "w:pPr") ?? make("w:pPr")), undefined], after: [look(pPr), undefined] });
      const inner = p.children.filter((c) => c !== pPr);
      p.children = [pPr, ...this.around("paraFormat", change, inner, key, this.restyled!.group)];
      without(pPr, "w:pPrChange");
      this.restyled = undefined;
    }
    this.properties(pPr, "paragraph");
    const numPr = child(pPr, "w:numPr");
    if (numPr) this.properties(numPr, "paragraph");
    const sectPr = child(pPr, "w:sectPr");
    if (sectPr) this.properties(sectPr, "section");
    const mark = child(pPr, "w:rPr");
    if (!mark) return p;
    // The paragraph's end came or went. It stands at the end, where the importer finds the
    // last of the pieces that line breaks may make of this paragraph.
    const [came, went] = [child(mark, "w:ins") ?? child(mark, "w:moveTo"), child(mark, "w:del") ?? child(mark, "w:moveFrom")];
    if (came && !this.row) p.children.push(...this.point("joinIns", came));
    if (came && this.row === "went") this.warn(...PARAGRAPHS, ["paragraph-break", this.key()]); // it is there if the row comes back
    if (went && this.row !== "went" && this.row !== "both") p.children.push(...this.point("joinDel", went));
    without(mark, "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange");
    return p;
  }

  /** Where a paragraph got another style, text with a look of its own is written as deleted and
   *  added, for Word's sake. Here only its look has changed. */
  private rejoin(n: XmlEl): void {
    const only = (x: XmlEl | undefined, tag: string): XmlEl | undefined => {
      const [r, more] = x?.tagName === tag ? elsOf(x) : [];
      return r?.tagName === "w:r" && !more && elsOf(r).every((c) => c.tagName === "w:rPr" || TEXT.includes(c.tagName)) ? r : undefined;
    };
    const says = (r: XmlEl): string => JSON.stringify(elsOf(r).filter((c) => c.tagName !== "w:rPr").map((c) => [c.tagName === "w:delText" ? "w:t" : c.tagName, c.tagName === "w:t" || c.tagName === "w:delText" ? c.children.join("") : c.attributes]));
    const out: XmlChild[] = [];
    for (const c of n.children) {
      const last = out.at(-1);
      const [gone, came] = [last !== undefined && isEl(last) ? only(last, "w:del") : undefined, isEl(c) ? only(c, "w:ins") : undefined];
      const by = ["w:author", "w:date"].every((k) => isEl(c) && attrOf(c, k) === attrOf(last as XmlEl | undefined, k));
      if (isEl(c) && c.tagName === "w:hyperlink") this.rejoin(c);
      if (!gone || !came || !by || says(gone) !== says(came) || [gone, came].some((x) => child(child(x, "w:rPr"), "w:rPrChange"))) { out.push(c); continue; }
      const change = make("w:rPrChange", { ...((c as XmlEl).attributes as Record<string, string>) }, [make("w:rPr", {}, child(gone, "w:rPr")?.children ?? [])]);
      out[out.length - 1] = { ...came, children: [make("w:rPr", {}, [...(child(came, "w:rPr")?.children ?? []), change]), ...came.children.filter((x) => !isEl(x) || x.tagName !== "w:rPr")] };
    }
    n.children = out;
  }

  /** In a paragraph whose look changed: with another style its text looked otherwise too. */
  private restyled: { by: XmlEl; style: string | undefined; group: string } | undefined;
  private probe(p: Record<"before" | "after", [pPr: XmlEl | undefined, rPr: XmlEl | undefined]>): string {
    const key = JSON.stringify(p);
    this.probes.set(key, p);
    return key;
  }

  private inlines(nodes: XmlChild[], style: string | undefined, inside: XmlEl[] = []): XmlChild[] {
    return nodes.flatMap((node): XmlChild[] => {
      if (!isEl(node)) return [node];
      const common = this.anywhere(node);
      if (common) return common;
      switch (node.tagName) {
        case "w:moveTo": case "w:ins":
          if (node.tagName === "w:moveTo") this.moved();
          // Text added to a row that was removed is in the document neither with nor without
          // that. All text of a row that was added came with it.
          if (this.row === "went") return [];
          if (this.row) return this.inlines(node.children, style, inside);
          if (hasPicture(node)) this.warn(...IMAGES, ["picture", this.keyOf(node)]);
          if (isColumnBreak(node)) return [...node.children, ...this.point("columnIns", node)];
          if (hasBreak(node)) this.warn(...BREAKS, ["page-break", this.keyOf(node)]);
          // A formula that is all of its line stays there, and can't be tracked.
          if (this.lone && child(node, "m:oMathPara")) {
            this.warn("review-equations", EQUATIONS, ["equation", this.key()]);
            return node.children;
          }
          return this.around("ins", node, this.inlines(node.children, style, [...inside, node]));
        case "w:moveFrom": case "w:del":
          if (node.tagName === "w:moveFrom") this.moved();
          if (this.row === "went" || this.row === "both") return this.inlines(node.children, style, [...inside, node]);
          if (isColumnBreak(node)) return [...node.children, ...this.point("columnDel", node)];
          return this.around("del", node, this.inlines(node.children, style, [...inside, node]));
        case "w:hyperlink": case "w:smartTag": case "w:sdt": case "w:sdtContent": case "w:fldSimple": case "w:customXml": case "w:dir": case "w:bdo":
          node.children = this.inlines(node.children, style, inside);
          return [node];
        case "m:oMathPara":
          // In the line it can be tracked.
          return inside.length > 0 ? elsOf(node).filter((c) => c.tagName === "m:oMath") : [node];
        case "w:r":
          return this.run(node, style, inside);
        default:
          return [node];
      }
    });
  }

  /** What is in a row that went comes back with it, if that is refused, as it looked before. */
  private goBack(props: XmlEl, tag: "w:rPrChange" | "w:pPrChange", stays: string[]): void {
    const change = child(props, tag);
    if (!change) return;
    this.warn("review-removed-rows", "Changed formatting in table rows that were removed is not shown. If a row comes back, it looks as before.");
    props.children = [...(elsOf(change)[0]?.children ?? []), ...props.children.filter((c) => isEl(c) && stays.includes(c.tagName))];
  }

  private moved(): void {
    this.warn("review-moves", "Text that was moved is shown as deleted in one place and added in the other.");
  }

  /** The fields we are in, and what the changes were in which each began. */
  private readonly fields: { by: ("ins" | "del")[]; code: string; separated: boolean; shown: boolean; partly: boolean }[] = [];
  /** Only what a field shows is text here. Word may say that a field was added or deleted, but not
   *  that this was, or a field shows nothing. A page number is there also when it is empty, as our
   *  writer leaves it. */
  private fieldsIn(r: XmlEl, inside: XmlEl[]): void {
    const by = [...new Set(inside.map((n) => (n.tagName === "w:del" || n.tagName === "w:moveFrom" ? ("del" as const) : ("ins" as const))))];
    for (const c of elsOf(r)) {
      const last = this.fields.at(-1);
      const type = c.tagName === "w:fldChar" ? attrOf(c, "w:fldCharType") : undefined;
      if (type === "begin") this.fields.push({ by, code: "", separated: false, shown: false, partly: false });
      else if (type === "separate" && last) {
        last.separated = true;
        last.shown = last.by.every((x) => by.includes(x)) && /^\s*(PAGE|NUMPAGES)(?![^\s\\])/i.test(last.code);
      } else if (c.tagName === "w:instrText" && last) last.code += c.children.join("");
      else if (type === "end") {
        const field = this.fields.pop();
        if (field?.by.length && (!field.shown || field.partly)) this.warn("review-fields", "Some fields were added or deleted in tracked changes in a way that can't be shown. They are in the document as if nobody had changed them.", ["field", this.key()]);
      } else if (TEXT.includes(c.tagName) || isEmbedded(c)) {
        for (const field of this.fields.slice(-50)) { // Word allows 20 in each other
          if (!field.separated) continue;
          field.shown = true;
          field.partly ||= !field.by.every((x) => by.includes(x));
        }
      }
    }
  }

  private run(r: XmlEl, style: string | undefined, inside: XmlEl[]): XmlChild[] {
    const deleted = inside.some((n) => n.tagName === "w:del" || n.tagName === "w:moveFrom");
    if (deleted) {
      // In a row that went they go with it, and come back with it.
      if (this.row !== "went" && this.row !== "both") {
        if (hasPicture(r)) this.warn(...IMAGES, ["picture", this.keyOf(inside.at(-1)!)]);
        r.children = r.children.filter((c) => !isEl(c) || !isPicture(c));
        // If it can't be kept, its picture doesn't come back in its place.
        for (const c of elsOf(r)) if (isEmbedded(c)) c.attributes[WENT] = "1";
        if (hasBreak(r)) this.warn(...BREAKS, ["page-break", this.keyOf(inside.at(-1)!)]);
        r.children = r.children.filter((c) => !isEl(c) || !isBreak(c));
      }
      for (const c of elsOf(r)) c.tagName = { "w:delText": "w:t", "w:delInstrText": "w:instrText" }[c.tagName] ?? c.tagName;
    }
    for (const c of elsOf(r)) if (isPicture(c)) this.textBoxes(c);
    if (!this.row) this.fieldsIn(r, inside);
    const out: XmlChild[] = [];
    const comment = child(r, "w:commentReference");
    if (comment) {
      without(r, "w:commentReference");
      if (!this.ranged.has(attrOf(comment, "w:id") ?? "")) out.push(...this.commentStart(comment), ...this.commentEnd(comment));
      if (elsOf(r).every((c) => c.tagName === "w:rPr")) return out;
    }
    const rPr = child(r, "w:rPr");
    if (rPr && this.row === "went") this.goBack(rPr, "w:rPrChange", []);
    const change = child(rPr, "w:rPrChange");
    without(rPr ?? r, "w:rPrChange", "w:ins", "w:del", "w:moveFrom", "w:moveTo");

    const { restyled } = this;
    const by = change ?? (restyled && restyled.style !== style ? restyled.by : undefined);
    if (!by || (this.row && this.row !== "came")) return [...out, r];

    const styled = (id: string | undefined): XmlEl | undefined => (id ? make("w:pPr", {}, [make("w:pStyle", { "w:val": id })]) : undefined);
    const [now, before] = [rPr && make("w:rPr", {}, [...rPr.children]), child(change, "w:rPr")];
    const key = this.probe({ before: [styled(restyled ? restyled.style : style), change ? before && make("w:rPr", {}, before.children) : now], after: [styled(style), now] });
    const together = restyled && attrOf(restyled.by, "w:author") === attrOf(by, "w:author") ? restyled.group : undefined;
    const around = this.around("format", by, [r], key, together);
    this.marks.at(-1)!.said = !!change && JSON.stringify(before?.children ?? []) !== JSON.stringify(rPr!.children);
    return [...out, ...around];
  }

  // ---- tables ----

  private table(tbl: XmlEl): XmlEl {
    if (this.inBox) {
      const marks = partsOf(tbl, "w:tr").map((tr) => ["w:ins", "w:del"].filter((tag) => child(child(tr, "w:trPr"), tag)));
      const whole = ["w:ins", "w:del"].some((tag) => marks.every((m) => m.includes(tag)));
      for (const m of this.row ? [] : marks.filter((x) => x.length > 0).slice(0, whole ? 1 : undefined)) for (const _ of m) this.warn(...OUTSIDE, ["text-box", this.key()]);
      tbl.children = tbl.children.filter((c) => !isEl(c) || !child(child(c, "w:trPr"), "w:del"));
      for (const tr of elsOf(tbl)) without(child(tr, "w:trPr") ?? tr, "w:ins");
    }
    // As text that was added there. Without any row it would be no table, and is left out.
    if (this.row === "went") dropRows(tbl);
    const rows = partsOf(tbl, "w:tr");
    const state = rows.map((tr) => {
      const trPr = child(tr, "w:trPr");
      return { tr, trPr, came: child(trPr, "w:ins"), went: child(trPr, "w:del") };
    });
    const all = (which: "came" | "went"): boolean => rows.length > 0 && state.every((s) => s[which]);
    const whole = { came: all("came"), went: all("went") };
    for (const c of elsOf(tbl)) if (c.tagName === "w:tblPr" || c.tagName === "w:tblGrid") this.properties(c, "table");
    for (const [i, { tr, trPr, came, went }] of state.entries()) {
      if (trPr) {
        without(trPr, "w:ins", "w:del");
        this.properties(trPr, "table");
      }
      for (const x of elsOf(tr)) if (x.tagName === "w:tblPrEx") this.properties(x, "table");
      for (const tc of partsOf(tr, "w:tc")) {
        const tcPr = child(tc, "w:tcPr");
        if (tcPr) this.properties(tcPr, "table");
        const outer = this.row;
        const [isNew, isOld] = [came || outer === "came" || outer === "both", went || outer === "went" || outer === "both"];
        this.row = isNew && isOld ? "both" : isOld ? "went" : isNew ? "came" : undefined;
        tc.children = this.blocks(tc.children);
        this.row = outer;
      }
      // One can have come by one person and gone by another. In a table in a row that came or went
      // that was said already.
      // What a cell of an earlier row covers isn't imported, and neither would the mark be.
      // In a table in the cell it would be about a row of that one.
      const own = partsOf(tr, "w:tc").find((c) => !coveredFromAbove(c));
      const p = (own && partsOf(own, "w:p")[0]) ?? find(own ?? tr, "w:p");
      if (came && !this.row && !(whole.came && i > 0)) p?.children.push(...this.point(whole.came ? "tableIns" : "rowIns", came));
      if (went && (!this.row || this.row === "came") && !(whole.went && i > 0)) p?.children.push(...this.point(whole.went ? "tableDel" : "rowDel", went));
    }
    return tbl;
  }
}

/** A table without the rows that were added, for one in a row that was removed. */
function dropRows(n: XmlEl): void {
  n.children = n.children.filter((c) => !isEl(c) || c.tagName !== "w:tr" || !child(child(c, "w:trPr"), "w:ins"));
  for (const c of elsOf(n)) if (/^w:(?:sdt|sdtContent|customXml|ins|moveTo)$/.test(c.tagName)) dropRows(c);
}

/** Rows or cells, also those in content controls. */
const partsOf = (n: XmlEl, tag: string): XmlEl[] =>
  elsOf(n).flatMap((c) => (c.tagName === tag ? [c] : /^w:(?:sdt|sdtContent|customXml|ins|moveTo)$/.test(c.tagName) ? partsOf(c, tag) : []));

function coveredFromAbove(tc: XmlEl): boolean {
  const merge = child(child(tc, "w:tcPr"), "w:vMerge");
  return !!merge && (attrOf(merge, "w:val") ?? "continue") === "continue";
}

// ---- comments ------------------------------------------------------------------------------

interface WordComment {
  comment: Comment;
  /** Identifies it for commentsExtended.xml: the id of its last paragraph. */
  paraId: string | undefined;
  parent?: string | undefined;
  done?: boolean;
}

/** The key of a comment. In a damaged file several can have the same id: `n` is which of them. */
const commentKey = (id: string, n: number): string => (n === 0 ? id : `${id}\n${n}`);

function readComments(archive: Archive, part: string): Map<string, WordComment> {
  const rels = parseRelationships(archive.text(relsPartFor(part)) ?? "<Relationships/>", part);
  const file = (type: string): string | undefined => {
    const rel = findByType(rels, type);
    return (rel && !rel.external ? archive.text(rel.target) : undefined) ?? archive.text(`word/${type}.xml`);
  };
  const out = new Map<string, WordComment>();
  const xml = file("comments");
  const root = xml === undefined ? undefined : child(parsePart(xml, "comments.xml"), "w:comments");
  const sameId = new Map<string, number>();
  for (const c of root ? elsOf(root).filter((n) => n.tagName === "w:comment") : []) {
    const paragraphs = elsOf(c).filter((n) => n.tagName === "w:p");
    const body: Run[] = paragraphs.flatMap((p, i) => [...(i > 0 ? [plainRun("\n")] : []), ...runsOf(p)]);
    const id = attrOf(c, "w:id") ?? "";
    const n = sameId.get(id) ?? 0;
    sameId.set(id, n + 1);
    out.set(commentKey(id, n), {
      paraId: attrOf(paragraphs.at(-1), "w14:paraId")?.toUpperCase(),
      comment: { id: freshId(), author: fileAuthor(attrOf(c, "w:author")), body: body.length ? body : [plainRun("")], createdAt: timeOf(attrOf(c, "w:date")) },
    });
  }
  const more = file("commentsExtended");
  const byPara = new Map([...out.values()].flatMap((c) => (c.paraId ? [[c.paraId, c] as const] : [])));
  for (const ex of more === undefined ? [] : elsOf(child(parsePart(more, "commentsExtended.xml"), "w15:commentsEx") ?? make(""))) {
    const c = byPara.get(attrOf(ex, "w15:paraId")?.toUpperCase() ?? "");
    if (!c) continue;
    c.parent = attrOf(ex, "w15:paraIdParent")?.toUpperCase();
    c.done = ["1", "true"].includes(attrOf(ex, "w15:done") ?? "");
  }
  // When it was in UTC is in another part, by an id that is in a third.
  const [ids, utc] = [file("commentsIds"), file("commentsExtensible")];
  if (ids === undefined || utc === undefined) return out;
  const byDurable = new Map(elsOf(child(parsePart(ids, "commentsIds.xml"), "w16cid:commentsIds") ?? make("")).map((x) => [attrOf(x, "w16cid:durableId")?.toUpperCase() ?? "", byPara.get(attrOf(x, "w16cid:paraId")?.toUpperCase() ?? "")]));
  byDurable.delete("");
  for (const ex of elsOf(child(parsePart(utc, "commentsExtensible.xml"), "w16cex:commentsExtensible") ?? make(""))) {
    const c = byDurable.get(attrOf(ex, "w16cex:durableId")?.toUpperCase() ?? "");
    if (c) c.comment.createdAt = timeOf(undefined, attrOf(ex, "w16cex:dateUtc")) || c.comment.createdAt;
  }
  return out;
}

const plainRun = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...style } });
/** A comment's text, with as much formatting as a comment here can have. */
function runsOf(p: XmlEl): Run[] {
  return elsOf(p).flatMap((n): Run[] => {
    if (n.tagName !== "w:r") return ["w:hyperlink", "w:ins", "w:smartTag"].includes(n.tagName) ? runsOf(n) : [];
    const text = elsOf(n).map((c) => ({ "w:t": c.children.join(""), "w:tab": "\t", "w:br": "\n", "w:cr": "\n" })[c.tagName] ?? "").join("");
    const on = (tag: string): boolean => {
      const x = child(child(n, "w:rPr"), tag);
      return x !== undefined && !["0", "false", "none", "off"].includes(attrOf(x, "w:val") ?? "1");
    };
    return text ? [plainRun(text, { bold: on("w:b"), italic: on("w:i"), underline: on("w:u"), strikethrough: on("w:strike") })] : [];
  });
}

// ---- 3. from bookmarks to the review layer --------------------------------------------------

function siblings(doc: Document, id: string): { list: Block[]; index: number } | undefined {
  for (const list of lists(doc)) {
    const index = list.findIndex((b) => b.id === id);
    if (index >= 0) return { list, index };
  }
  return undefined;
}
const lengthOf = (b: Block): number => (b.kind === "paragraph" ? textOfRuns(b.runs).length : 0);
/** The table and row a paragraph is in. */
function rowOf(blocks: Block[], id: string): { table: TableBlock; row: number } | undefined {
  for (const b of blocks) {
    if (b.kind !== "table") continue;
    for (const [row, r] of b.rows.entries()) {
      for (const c of r.cells) {
        const deeper = rowOf(c.blocks, id);
        if (deeper) return deeper;
        if (c.blocks.some((x) => x.id === id)) return { table: b, row };
      }
    }
  }
  return undefined;
}

/** A field that is only kept is written as one piece, which came or went as a whole. One in whose
 *  text something changed is only text, or that change would be about all of it. */
function onlyWholeFields(doc: Document, paragraphs: readonly Paragraph[], suggestions: readonly Suggestion[]): void {
  const changed = new Map<string, { from: number; to: number }[]>();
  for (const { kind, anchor } of suggestions) {
    if (kind === "format") continue;
    const at = { from: anchor.start.offset, to: anchor.end.offset };
    changed.get(anchor.start.blockId)?.push(at) ?? changed.set(anchor.start.blockId, [at]);
  }
  const partly = new Set<string>();
  for (const p of paragraphs) {
    const changes = changed.get(p.id);
    if (!changes) continue;
    const places = new Map<string, { from: number; to: number }>();
    let at = 0;
    for (const { text, style } of p.runs) {
      const id = style.fieldId;
      const def = id === undefined ? undefined : doc.fields?.[id];
      if (def?.kind === "builtin" && !def.spec && !isForeignField(def)) places.set(id!, { from: places.get(id!)?.from ?? at, to: at + text.length });
      at += text.length;
    }
    for (const [id, f] of places) if (changes.some((c) => c.from < f.to && c.to > f.from && (c.from > f.from || c.to < f.to))) partly.add(id);
    p.runs = p.runs.map((r) => {
      if (!partly.has(r.style.fieldId ?? "")) return r;
      const { fieldId: _, ...style } = r.style;
      return { ...r, style };
    });
  }
  if (partly.size) doc.fields = Object.fromEntries(Object.entries(doc.fields!).filter(([id]) => !partly.has(id)));
}

function build(imported: Document, marks: Mark[], prefix: string, comments: Map<string, WordComment>, warn: Warn, tracked: boolean): { doc: Document; review: ReviewLayer } {
  // Take our bookmarks, and the paragraphs that only showed formatting, out again.
  let doc: Document = { ...imported };
  const at: Places = new Map();
  const others = Object.entries(doc.bookmarks ?? {}).filter(([name, range]) => !name.startsWith(prefix) || (at.set(Number(name.slice(prefix.length)), range), false));
  if (others.length) doc.bookmarks = Object.fromEntries(others);
  else delete doc.bookmarks;
  for (const [n, m] of marks.entries()) if (!at.has(n)) warn("review-lost", "Some tracked changes or comments have no place in the document, and what they are about was read as normal text.", m.kind === "comment" ? undefined : ["other", m.key!]);
  const looks = new Map<string, Paragraph>();
  const probes = new Set<string>();
  for (const [n, m] of marks.entries()) {
    const which = m.kind === "format" ? /^(?:before|after) /.exec(m.ref!) : null;
    const id = at.get(n)?.start.blockId;
    if (!which || id === undefined) continue;
    const p = doc.blocks.find((b): b is Paragraph => b.id === id && b.kind === "paragraph");
    if (p?.runs[0]) looks.set(m.ref!, p);
    probes.add(id);
    at.delete(n);
  }
  if (probes.size) doc.blocks = doc.blocks.filter((b) => !probes.has(b.id));
  doc = withoutUnreachable(doc, marks, at, looks, prefix, warn, tracked);
  return suggested(doc, marks, at, looks, comments, warn, tracked);
}

type Places = Map<number, { start: DocPosition; end: DocPosition }>;

/** Nobody could accept or reject what edits don't reach: what is in a table within a table, in a
 *  header of an earlier section, and in a text box in a table or a group. So that is accepted. Only
 *  text in tables within tables stays as it is with `tracked`, and is written for Word again. */
function withoutUnreachable(doc: Document, marks: Mark[], at: Places, looks: ReadonlyMap<string, Paragraph>, prefix: string, warn: Warn, tracked: boolean): Document {
  const isText = ({ kind }: Mark): boolean => kind === "ins" || kind === "del" || kind === "format";
  // A picture or text box that a row begins with has the mark of the row, and is no paragraph.
  const near = new Set(storiesOf(doc).flat().flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)) : [b])).map((b) => b.id));
  const far = [...at].filter(([, { start }]) => !near.has(start.blockId) && !locateParagraph(doc, start.blockId));
  if (far.length === 0) return doc;
  // By their paragraph, and in their order: there can be thousands of tables, and as many changes.
  const farIn = new Map<string, { n: number; nth: number }[]>();
  for (const [nth, [n, { start }]] of far.entries()) farIn.get(start.blockId)?.push({ n, nth }) ?? farIn.set(start.blockId, [{ n, nth }]);
  const settle = (list: Block[], inTable: boolean, header = false): Block[] => {
    const own = new Set(inOrder(list).map((b) => b.id));
    const ids = new Set([...own, ...boxesIn(list).flat().map((b) => b.id)]);
    const here = [...ids].flatMap((id) => farIn.get(id) ?? []).sort((x, y) => x.nth - y.nth).map(({ n }) => n).filter((n) => at.has(n));
    const settled = here.filter((n) => !inTable || !own.has(at.get(n)!.start.blockId) || (marks[n]!.kind !== "comment" && !(tracked && isText(marks[n]!))));
    if (settled.length === 0) return list;
    for (const n of settled) {
      const m = marks[n]!;
      const place = header ? "earlier-header" : inTable && own.has(at.get(n)!.start.blockId) ? "table-in-table" : "text-box";
      if (tracked) warn(...OUTSIDE, m.kind === "comment" ? undefined : [place, m.key!]);
      else warn(...ACCEPTED);
    }
    // The places of all else go along as bookmarks, as the document's own do.
    const stays = here.filter((n) => !settled.includes(n));
    const named = Object.entries(doc.bookmarks ?? {}).filter(([, range]) => ids.has(range.start.blockId));
    const bookmarks = Object.fromEntries([...named, ...stays.map((n) => [`${prefix}${n}`, at.get(n)!] as const)]);
    const alone: Document = { section: { pageWidthPx: doc.section.pageWidthPx, pageHeightPx: doc.section.pageHeightPx, marginPx: doc.section.marginPx }, blocks: list, bookmarks };
    const places: Places = new Map(settled.filter((n) => marks[n]!.kind !== "comment").map((n) => [n, at.get(n)!]));
    for (const n of settled) at.delete(n);
    const inner = withoutUnreachable(alone, marks, places, looks, prefix, warn, tracked);
    const renumbered = new Map([...places.keys()].sort((x, y) => x - y).map((n, i) => [n, i]));
    let { doc: now, review } = suggested(inner, [...renumbered.keys()].map((n) => marks[n]!), new Map([...places].map(([n, range]) => [renumbered.get(n)!, range])), looks, new Map(), warn, false);
    for (const { id } of review.suggestions.filter((s) => s.kind === "delete")) {
      const { start, end } = review.suggestions.find((s) => s.id === id)!.anchor;
      const next = applyEdit(now, { type: "deleteRange", blockId: start.blockId, start: start.offset, end: end.offset });
      [now, review] = [next.doc, rebaseReview(review, next.mapPosition)];
    }
    // Another call around this one has its own there too, and takes them back itself.
    const back = new Set(stays.map((n) => `${prefix}${n}`));
    for (const [name, range] of Object.entries(now.bookmarks ?? {})) {
      if (back.has(name)) at.set(Number(name.slice(prefix.length)), range);
      else doc.bookmarks![name] = range;
    }
    return now.blocks;
  };
  type Shape = Pick<ShapeBlock, "text" | "group">;
  const group = <S extends Shape>(b: S): S => (b.group ? { ...b, group: { ...b.group, children: b.group.children.map((c) => ({ ...c, shape: inGroup(c.shape) })) } } : b);
  const inGroup = <S extends Shape>(b: S): S => group(b.text ? { ...b, text: { ...b.text, blocks: settle(b.text.blocks, false) as Paragraph[] } } : b);
  const page = (blocks: Block[]): Block[] => blocks.map((b) => {
    if (b.kind === "shape") return group(b);
    if (b.kind !== "table") return b;
    return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: settle(c.blocks, true) })) })) };
  });
  // Sections can have the same one, and go on doing so.
  const known = new Map<Block[], Block[]>();
  const shared = (blocks: Block[]): Block[] => {
    if (!known.has(blocks)) known.set(blocks, settle(blocks, false, true));
    return known.get(blocks)!;
  };
  const bandsOf = <S extends SectionPatch>(section: S, to: (blocks: Block[]) => Block[]): S => ({ ...section, ...Object.fromEntries(BAND_CONTAINERS.flatMap((band) => (section[band] ? [[band, to(section[band])]] : []))) });
  const blocks = page(doc.blocks).map((b): Block => {
    const ends = b.kind === "paragraph" ? b.style.sectionBreak : undefined;
    return ends ? { ...(b as Paragraph), style: { ...(b as Paragraph).style, sectionBreak: { ...ends, props: bandsOf(ends.props, shared) } } } : b;
  });
  const next: Document = { ...doc, blocks, section: bandsOf(doc.section, page) };
  return renumberedNotes(doc, next).reduce((d, op) => attempt(d, op)?.doc ?? d, next);
}

/** The document as the editor has it, with its suggestions and comments. */
function suggested(imported: Document, marks: Mark[], at: Places, looks: ReadonlyMap<string, Paragraph>, comments: Map<string, WordComment>, warn: Warn, tracked: boolean): { doc: Document; review: ReviewLayer } {
  let doc = imported;
  // What only said something about the next one goes too.
  const next = new Map<string, Block | undefined>();
  for (const list of lists(doc)) list.forEach((b, i) => next.set(b.id, list[i + 1]));
  const holders = new Set<string>();
  for (const [n, m] of marks.entries()) {
    const holder = m.kind.startsWith("next") ? at.get(n)?.start.blockId : undefined;
    if (holder === undefined) continue;
    holders.add(holder);
    const about = next.get(holder);
    if (!about) { at.delete(n); continue; }
    // The importer couldn't make it a block of its own.
    if (about.kind === "paragraph") m.kind = m.kind === "nextIns" ? "joinIns" : "joinDel";
    const point = { blockId: about.id, offset: about.kind === "paragraph" ? lengthOf(about) : 0 };
    at.set(n, { start: point, end: point });
  }
  if (holders.size) doc = withStories(doc, (blocks) => withoutBlocks(blocks, holders));
  // Removing a table needs something else to remain, which Word always has after it.
  for (const list of lists(doc)) {
    const gone = marks.some((m, n) => m.kind === "tableDel" && at.has(n) && list.some((b) => b.kind === "table" && inOrder([b]).some((x) => x.id === at.get(n)!.end.blockId)));
    if (gone && !list.some((b) => b.kind !== "table")) list.push({ kind: "paragraph", id: freshId(), revision: 0, runs: [], style: { ...DEFAULT_PARA_STYLE } });
  }

  /** The stretches of a range, one for each paragraph it touches. */
  const order = [...lists(doc)].flatMap((list) => list).filter((b): b is Paragraph => b.kind === "paragraph");
  const place = new Map(storiesOf(doc).flatMap(inOrder).map((b, i) => [b.id, i]));
  const byPlace = [...order].sort((a, b) => place.get(a.id)! - place.get(b.id)!);
  const stretches = ({ start, end }: { start: DocPosition; end: DocPosition }): { blockId: string; from: number; to: number }[] => {
    const [i, j] = [byPlace.findIndex((b) => b.id === start.blockId), byPlace.findIndex((b) => b.id === end.blockId)];
    return byPlace.slice(i, j + 1).map((b, k, all) => ({ blockId: b.id, from: k === 0 ? start.offset : 0, to: k === all.length - 1 ? end.offset : lengthOf(b) })).filter((s) => s.to > s.from);
  };

  let review = noReview();
  const unseen = (): void => warn("review-unseen-format", "Some tracked changes are about formatting that makes no difference here, and were accepted.");

  // Text. Word cuts one edit into many pieces; put them together again.
  const latest: Partial<Record<Suggestion["kind"], Suggestion>> = {};
  for (const [n, m] of marks.entries()) {
    const range = at.get(n);
    if (!range || !(m.kind === "ins" || m.kind === "del" || m.kind === "format")) continue;
    let extra: Partial<Suggestion> = {};
    if (m.kind === "format") {
      const [before, after] = [looks.get(`before ${m.ref}`)?.runs[0]!.style, looks.get(`after ${m.ref}`)?.runs[0]!.style];
      if (!before || !after) { unseen(); continue; }
      const changed = [...new Set([...Object.keys(before), ...Object.keys(after)])].filter((k) => JSON.stringify(before[k as keyof CharStyle]) !== JSON.stringify(after[k as keyof CharStyle]));
      if (changed.length === 0) { if (m.said) unseen(); continue; }
      const only = (s: CharStyle): Partial<CharStyle> => Object.fromEntries(changed.filter((k) => s[k as keyof CharStyle] !== undefined).map((k) => [k, s[k as keyof CharStyle]]));
      const cleared = changed.filter((k) => before[k as keyof CharStyle] === undefined) as (keyof CharStyle)[];
      extra = { patch: only(after), inverse: only(before), ...(cleared.length ? { inverseUnset: cleared } : {}) };
    }
    const pieces = stretches(range);
    const groupId = m.group ?? (pieces.length > 1 ? freshId() : undefined);
    for (const { blockId, from, to } of pieces) {
      const kind = { ins: "insert", del: "delete", format: "format" }[m.kind] as Suggestion["kind"];
      const last = latest[kind];
      if (last && last.anchor.end.blockId === blockId && last.anchor.end.offset === from && last.author.id === m.author.id && Math.abs(last.createdAt - m.at) < 60_000 && JSON.stringify([last.patch, last.inverse]) === JSON.stringify([extra.patch, extra.inverse])) {
        last.anchor = { ...last.anchor, end: { blockId, offset: to } };
        continue;
      }
      latest[kind] = { id: freshId(), kind, anchor: { start: { blockId, offset: from }, end: { blockId, offset: to } }, author: m.author, createdAt: m.at, ...extra, ...(kind === "format" ? {} : { exact: true }), ...(groupId ? { groupId } : {}) };
      review.suggestions.push(latest[kind]!);
    }
  }

  if (tracked) onlyWholeFields(doc, order, review.suggestions);

  // Comments. Replies are comments of their own in Word, at the same place.
  const threads = new Map<string, CommentThread>();
  const roots = new Map([...comments.values()].flatMap((c) => (c.paraId ? [[c.paraId, c] as const] : [])));
  const placed = new Map<string, number>(); // by id, which of its comments had the last place
  for (const [n, m] of marks.entries()) {
    let c: WordComment | undefined;
    if (m.kind === "comment") {
      const last = placed.get(m.ref!) ?? -1;
      const now = comments.has(commentKey(m.ref!, last + 1)) ? last + 1 : Math.max(last, 0);
      placed.set(m.ref!, now);
      c = comments.get(commentKey(m.ref!, now));
    }
    const anchor = at.get(n);
    if (!c || !anchor || (c.parent && roots.has(c.parent))) continue;
    threads.set(c.comment.id, { id: freshId(), anchor, status: c.done ? "resolved" : "open", comments: [c.comment] });
  }
  for (const c of comments.values()) {
    let root = c;
    for (let hops = 0; root.parent && roots.has(root.parent) && hops < 100; hops++) root = roots.get(root.parent)!;
    const thread = threads.get(root.comment.id);
    if (!thread) warn("comments-lost", "Some comments don't say what they are about, and were left out.");
    else if (root !== c) thread.comments.push(c.comment);
  }
  for (const t of threads.values()) {
    const [first, ...replies] = t.comments;
    t.comments = [first!, ...replies.sort((a, b) => a.createdAt - b.createdAt)];
    review.threads.push(t);
  }

  // Structure. The document in the file has everything: what came and what went. Going
  // back from there over what came tells how to reject it; going on over what went leads
  // to the document as the editor shows it.
  const spots = [...at].map(([n, r]) => ({ m: marks[n]!, id: r.end.blockId })).filter((s) => /^(?:join|row|table|next|column)/.test(s.m.kind)).sort((a, b) => (place.get(b.id) ?? 0) - (place.get(a.id) ?? 0));
  const structural = (m: Mark, op: Op, inverse: Op, blockId: string, groupId: string, point: DocPosition = { blockId, offset: 0 }): Suggestion => ({
    id: freshId(), kind: "structural", anchor: { start: point, end: point }, author: m.author, createdAt: m.at, structural: { op: wireOps([op])[0]!, inverse: wireOps([inverse])[0]!, blockId, ...(op.type === "mergeParagraphs" ? { seam: true } : {}) }, groupId,
  });
  /** Whether everything in a paragraph is part of the same kind of change. */
  const wholly = (id: string, kind: "insert" | "delete"): boolean => {
    const b = order.find((x) => x.id === id);
    const covered = review.suggestions.filter((s) => s.kind === kind && s.anchor.start.blockId === id).reduce((n, s) => n + s.anchor.end.offset - s.anchor.start.offset, 0);
    return b !== undefined && covered >= lengthOf(b);
  };
  const endsStory = (id: string): boolean => ["footnote", "endnote", "shape"].includes(locateParagraph(doc, id)?.kind ?? "");
  const lost = (m: Mark): void => warn(...PARAGRAPHS, ["paragraph-break", m.key!]);

  // How paragraphs look is undone before what came, which goes by that.
  const looked: Suggestion[] = [];
  let past = doc;
  for (const [n, m] of marks.entries()) {
    const range = m.kind === "paraFormat" ? at.get(n) : undefined;
    const [before, after] = [looks.get(`before ${m.ref}`), looks.get(`after ${m.ref}`)];
    if (!range || !before || !after) continue;
    const [back, again] = [restyle("", after.style, before.style), restyle("", before.style, after.style)];
    if (!back || !again) { unseen(); continue; }
    const [i, j] = [range.start.blockId, range.end.blockId].map((id) => byPlace.findIndex((b) => b.id === id)) as [number, number];
    for (const { id } of i < 0 ? [] : byPlace.slice(i, j + 1)) {
      past = applyOp(past, { ...back, blockId: id }).doc;
      for (const { change } of layoutChanges(past, { ...again, blockId: id })) looked.push(structural(m, change.op, change.inverse, id, m.group!));
    }
  }

  /** With a paragraph that is joined with the one before it, its look is decided too. */
  const together = (id: string, groupId: string): void => {
    const groups = new Set(looked.filter((s) => s.structural!.blockId === id).map((s) => s.groupId));
    for (const s of [...looked, ...review.suggestions]) if (s.groupId !== undefined && groups.has(s.groupId)) s.groupId = groupId;
  };

  const came: Suggestion[][] = [];
  for (const { m, id } of spots) {
    const group = freshId();
    const spot = siblings(past, id);
    const own = spot?.list[spot.index];
    if (m.kind === "columnIns" && own?.kind === "paragraph") {
      const { columnBreakBefore: _none, ...without } = own.style;
      const op = restyle(id, own.style, without);
      if (!op) continue;
      const back = applyOp(past, op);
      came.push([structural(m, back.inverse, op, id, group)]);
      past = back.doc;
      continue;
    }
    if (/^join/.test(m.kind) && own && own.kind !== "paragraph") {
      lost(m); // a picture or a formula
      continue;
    }
    if (m.kind === "joinIns" && spot) {
      const [first, next] = [spot.list[spot.index] as Paragraph, spot.list[spot.index + 1]];
      if (next?.kind === "paragraph") {
        const merge = completeOp(past, { type: "mergeParagraphs", firstBlockId: id });
        const back = applyOp(past, merge);
        const records = [structural(m, back.inverse, merge, next.id, group)];
        together(next.id, group);
        past = back.doc;
        // In Word the paragraph that stays is the second one, with how it looks.
        const looks = restyle(id, first.style, next.style);
        if (looks) {
          const styled = applyOp(past, looks);
          records.unshift(structural(m, styled.inverse, looks, id, group));
          past = styled.doc;
        }
        came.push(records);
      } else if (!next && endsStory(id)) {
        continue; // its end is that of the note or text box, and stays with that
      } else if (wholly(id, "insert") && spot.list.length > 1) {
        const back = attempt(past, { type: "removeBlock", blockId: id });
        if (!back) { lost(m); continue; }
        came.push([structural(m, back.inverse, { type: "removeBlock", blockId: id }, id, group)]);
        past = back.doc;
      } else lost(m);
    }
    if (m.kind === "nextIns") {
      const op: Op = { type: "removeBlock", blockId: id };
      const back = attempt(past, op);
      if (!back) { lost(m); continue; }
      came.push([structural(m, back.inverse, op, id, group)]);
      past = back.doc;
    }
    const row = /^(?:row|table)Ins$/.test(m.kind) ? rowOf(storiesOf(past).flat(), id) : undefined;
    if (row) {
      const op: Op = m.kind === "tableIns" || row.table.rows.length === 1 ? { type: "removeBlock", blockId: row.table.id } : lineOpFor(row.table, { type: "removeTableRow", tableId: row.table.id, rowIndex: row.row });
      const back = attempt(past, op);
      if (!back) { lost(m); continue; }
      came.push([structural(m, back.inverse, op, row.table.id, group)]);
      past = back.doc;
    }
  }

  const went: Suggestion[] = [];
  const step = (op: Op): Op => {
    const next = applyEdit(doc, op); // the document's bookmarks go along
    doc = next.doc;
    review = rebaseReview(review, next.mapPosition);
    for (const s of went) s.anchor = { start: next.mapPosition(s.anchor.start), end: next.mapPosition(s.anchor.end) };
    return next.inverse;
  };
  for (const { m, id } of spots) {
    const group = freshId();
    const spot = siblings(doc, id);
    // What stands behind a picture was said above.
    if (m.kind === "joinDel" && spot?.list[spot.index]!.kind === "paragraph") {
      const [first, next] = [spot.list[spot.index] as Paragraph, spot.list[spot.index + 1]];
      if (next?.kind === "paragraph") {
        const looks = restyle(id, first.style, next.style);
        if (looks) went.push(structural(m, looks, step(looks), id, group));
        const merge = completeOp(doc, { type: "mergeParagraphs", firstBlockId: id });
        together(next.id, group);
        went.push(structural(m, merge, step(merge), id, group, { blockId: id, offset: lengthOf(first) }));
      } else if (!next && endsStory(id)) {
        continue;
      } else if (next && wholly(id, "delete") && containerOf(doc, id)) {
        const op: Op = { type: "removeBlock", blockId: id };
        went.push(structural(m, op, step(op), next.id, group));
      } else lost(m);
    }
    const own = spot?.list[spot.index];
    if (m.kind === "columnDel" && own?.kind === "paragraph") {
      const { columnBreakBefore: _none, ...without } = own.style;
      const op = restyle(id, own.style, without);
      if (op) went.push(structural(m, op, step(op), id, group));
    }
    if (m.kind === "nextDel") {
      const op: Op = { type: "removeBlock", blockId: id };
      const neighbour = (spot?.list[spot.index + 1] ?? spot?.list[spot.index - 1])?.id;
      if (!neighbour || !attempt(doc, op)) { lost(m); continue; }
      went.push(structural(m, op, step(op), neighbour, group));
    }
    const row = /^(?:row|table)Del$/.test(m.kind) ? rowOf(storiesOf(doc).flat(), id) : undefined;
    if (row) {
      const whole = m.kind === "tableDel" || row.table.rows.length === 1;
      const op: Op = whole ? { type: "removeBlock", blockId: row.table.id } : lineOpFor(row.table, { type: "removeTableRow", tableId: row.table.id, rowIndex: row.row });
      const around = siblings(doc, row.table.id);
      const neighbour = whole ? (around?.list[around.index + 1] ?? around?.list[around.index - 1])?.id : row.table.id;
      if (!neighbour || !attempt(doc, op)) { lost(m); continue; }
      const beside = besideRow(doc, op);
      const s = structural(m, op, step(op), neighbour, group);
      went.push({ ...s, structural: { ...s.structural!, ...beside } });
    }
  }
  const inOneOrder = [...came.reverse().flat(), ...looked, ...went];
  inOneOrder.forEach((s, i) => (s.structural!.order = i));
  review.suggestions.push(...inOneOrder);
  return { doc, review };
}

/** The texts of the text boxes among these, in tables and groups too. */
function boxesIn(blocks: readonly Block[]): Block[][] {
  const box = (b: Pick<ShapeBlock, "text" | "group">): Block[][] => [...(b.text ? [b.text.blocks] : []), ...(b.group?.children ?? []).flatMap((c) => box(c.shape))];
  return blocks.flatMap((b) => (b.kind === "shape" ? box(b) : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => boxesIn(c.blocks))) : []));
}

const withoutBlocks = (blocks: readonly Block[], gone: ReadonlySet<string>): Block[] =>
  blocks.filter((b) => !gone.has(b.id)).map((b) => (b.kind === "table" ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: withoutBlocks(c.blocks, gone) })) })) } : b));

const attempt = (doc: Document, op: Op) => {
  try {
    return applyOp(doc, op);
  } catch {
    return undefined;
  }
};

/** Make a paragraph look like another, or undefined if it does already. */
function restyle(blockId: string, from: ParaStyle, to: ParaStyle): Extract<Op, { type: "setParaStyle" }> | undefined {
  const { sectionBreak: _a, ...now } = from;
  const { sectionBreak: _b, ...then } = to;
  const keys = [...new Set([...Object.keys(now), ...Object.keys(then)])] as (keyof typeof now)[];
  const changed = keys.filter((k) => JSON.stringify(now[k]) !== JSON.stringify(then[k]));
  if (changed.length === 0) return undefined;
  const unset = changed.filter((k) => then[k] === undefined);
  return { type: "setParaStyle", blockId, patch: Object.fromEntries(changed.filter((k) => then[k] !== undefined).map((k) => [k, then[k]])), ...(unset.length ? { unset } : {}) };
}

/** All blocks in the order they are read. */
function inOrder(blocks: Block[]): Block[] {
  return blocks.flatMap((b) => [b, ...(b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => inOrder(c.blocks))) : [])]);
}
