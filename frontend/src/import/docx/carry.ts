// Keeps what the model doesn't know (shared/model/carried.ts), so that the exporter can write
// it back (export/docx/carry.ts).
import { bytesToBase64, type Carried, type CarriedPart } from "@cw/shared";
import { parseRelationships, relsPartFor, type Relationships } from "./relationships";
import { round2, twipsToPx } from "./units";
import { attr, children, el, els, numAttr, parseXml, rootEl, type XmlNode } from "./xml";
import type { Archive } from "./zip";

/** What is carried, by where it stands. Only elements that make sense on their own: none
 *  with a reference to something that may be gone or have another id later. */
export const CARRY = {
  /** w:rPr is that of the mark at its end: it says how large the number of a list is, and how
   *  high the last line at least. */
  pPr: ["w:rPr", "w:framePr", "w:suppressOverlap", "w:textDirection", "w:textboxTightWrap", "w:cnfStyle"],
  /** Lines spread in a way that is just justified here. */
  spread: ["w:jc"],
  /** Of the paragraph that a picture or shape is alone in. */
  objectPPr: ["w:keepNext", "w:keepLines", "w:ind"],
  /** Of a paragraph in a list, see `listPlace`. */
  listIndent: ["w:ind"],
  /** See `sizeAsRead`. */
  tableSize: ["w:tblW", "w:tblLayout"],
  tblPr: ["w:tblpPr", "w:tblCellSpacing"],
  /** The first four: see `isGap` in documentXml.ts. */
  trPr: ["w:gridBefore", "w:wBefore", "w:gridAfter", "w:wAfter", "w:cnfStyle", "w:jc", "w:tblCellSpacing"],
  /** Where a row is unlike its table, see `carryExceptions`. */
  exceptions: ["w:tblPrEx"],
  /** Its cells that continue one above: how wide and high they are. */
  continued: ["w:tr"],
  sectPr: ["w:footnotePr", "w:endnotePr", "w:paperSrc", "w:pgNumType", "w:formProt", "w:vAlign", "w:type", "w:noEndnote", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid"],
  /** Only how wide the gutter is. */
  pgMar: ["w:pgMar"],
  sdtPr: ["w:id", "w:dataBinding"],
  /** Of a control that is a form field: what the field begins with, and its instruction. */
  formField: ["w:fldChar", "w:instrText"],
  /** Of a table style, and of its borders. */
  tableStyle: ["w:tblInd", "w:tblCellMar", "w:tblW", "w:jc", "w:tblCellSpacing", "w:tblLayout"],
  tableStyleBorders: ["w:insideH", "w:insideV"],
  /** w:pPr: see `levelIndent`. */
  lvl: ["w:pPr", "w:lvlRestart", "w:pStyle", "w:isLgl", "w:suff", "w:legacy", "w:lvlJc"],
  abstractNum: ["w:nsid", "w:multiLevelType", "w:tmpl"],
  style: ["w:aliases", "w:next", "w:link", "w:autoRedefine", "w:hidden", "w:uiPriority", "w:semiHidden", "w:unhideWhenUsed", "w:qFormat", "w:locked"],
  /** In a style's w:rPr, when it names its font by the theme rather than by name. */
  styleRun: ["w:rFonts"],
  /** Of a run that refers to theme fonts. */
  themedRun: ["w:rFonts"],
  styles: ["w:docDefaults", "w:latentStyles"],
  settings: [
    "w:view", "w:zoom", "w:mirrorMargins", "w:gutterAtTop", "w:hideSpellingErrors", "w:hideGrammaticalErrors", "w:documentProtection",
    "w:autoHyphenation", "w:consecutiveHyphenLimit", "w:hyphenationZone", "w:doNotHyphenateCaps", "w:defaultTableStyle",
    "w:drawingGridHorizontalSpacing", "w:drawingGridVerticalSpacing", "w:displayHorizontalDrawingGridEvery", "w:displayVerticalDrawingGridEvery",
    "w:footnotePr", "w:endnotePr", "w:compat", "w:doNotAutoCompressPictures",
    "w:bookFoldRevPrinting", "w:bookFoldPrinting", "w:bookFoldPrintingSheets", "w:noPunctuationKerning", "w:characterSpacingControl",
    "w:strictFirstAndLastChars", "w:updateFields", "w:docVars", "w:themeFontLang", "w:clrSchemeMapping", "w:decimalSymbol", "w:listSeparator",
  ],
} as const;

/** In `carried` of a paragraph: where the page or section break is in the file that is before it
 *  or in it here. Of an empty one that isn't in the file: at the end of what stands "before" it,
 *  or at the start of what comes "after" it. In the paragraph itself, "own", at its start, so
 *  that it has a line in front of the break too, but none after it if it has no text. In an
 *  empty paragraph more, which Word gives no room: "folded". */
export const HOLDS = "w:p";

/** In `carried` of a paragraph that the file doesn't keep on the page of what comes "next" or
 *  "before" it, though it is kept there here: Word must not be told. */
export const LOOSE = "w:keepNext";

/** In `carried` of a paragraph, picture or shape that is one paragraph in the file with the block
 *  "before" or "after" it: a picture in a line of text is a block of its own here. With a "line"
 *  break in front of it. The two are written as one again if both say so. */
export const PIECE = "w:r";

/** In `carried` of a table style with the name of Word's own: it isn't the default. */
export const NOT_DEFAULT = "w:default";

/** In `carried` of a table with a style: its cells were read with every line they have, also those of
 *  the style's conditions, so that one they haven't is off. */
export const LINES_READ = "w:tcBorders";

/** The document variable that holds `Document.wordGoal`. */
export const WORD_GOAL_VAR = "WordCanvas.WordGoal";
/** The one that holds `order` of `Document.citationSettings`. Word has no numbered list by the alphabet. */
export const SOURCE_ORDER_VAR = "WordCanvas.SourceOrder";
/** What else we say of citations: "locked" if it was us who locked their fields, and "uk" if their pages are
 *  "с. 12", whatever language Word gives the text. */
export const SOURCES_VAR = "WordCanvas.Sources";

const escapeText = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
export const escapeAttr = (s: string): string => escapeText(s).replace(/"/g, "&quot;").replace(/\n/g, "&#10;").replace(/\t/g, "&#9;");

/** A node as XML again, or undefined if it uses a prefix that wouldn't be known where it is
 *  written later. */
export function xmlOf(node: XmlNode, known: ReadonlySet<string>): string | undefined {
  const declared = Object.keys(node.attributes).flatMap((a) => (a.startsWith("xmlns:") ? [a.slice(6)] : []));
  const here = declared.length ? new Set([...known, ...declared]) : known;
  const fits = (name: string): boolean => {
    const i = name.indexOf(":");
    return i < 0 || ["xmlns", "xml"].includes(name.slice(0, i)) || here.has(name.slice(0, i));
  };
  if (!fits(node.tagName) || !Object.keys(node.attributes).every(fits)) return undefined;
  const attrs = Object.entries(node.attributes).map(([k, v]) => ` ${k}="${escapeAttr(v ?? "")}"`).join("");
  let inner = "";
  for (const c of node.children) {
    const part = typeof c === "string" ? escapeText(c) : xmlOf(c as XmlNode, here);
    if (part === undefined) return undefined;
    inner += part;
  }
  return inner ? `<${node.tagName}${attrs}>${inner}</${node.tagName}>` : `<${node.tagName}${attrs}/>`;
}
/** Prefixes that every part we write declares. The defaults of a newer Word say w14:ligatures. */
export const PLAIN: ReadonlySet<string> = new Set(["w", "w14"]);

/** Those a shape may have. */
export const DRAWING: ReadonlySet<string> = new Set(["a"]);

/** What of these a property element has. */
export function carry(from: XmlNode | undefined, tags: readonly string[]): Carried | undefined {
  if (!from) return undefined;
  let out: Carried | undefined;
  for (const c of children(from)) {
    if (!tags.includes(c.tagName) || out?.[c.tagName] !== undefined) continue;
    const xml = xmlOf(c, PLAIN);
    if (xml !== undefined) (out ??= {})[c.tagName] = xml;
  }
  return out;
}

/** Bullets of the symbol fonts: their number there, the character that looks like it, the font. */
export const SYMBOL_BULLETS: readonly (readonly [number, string, "symbol" | "wingdings"])[] = [
  [0xf0b7, "•", "symbol"], [0xf0a7, "▪", "wingdings"], [0xf06f, "▫", "wingdings"], [0xf0d8, "‣", "wingdings"], [0xf0fc, "✔", "wingdings"],
];

/** Where a level of a list stands, from its w:pPr. Without a w:ind, the model has a place of its own for it. One that
 *  doesn't let the number hang has it where the text starts, or further in (w:firstLine). Up to 0.19 such a number hung
 *  as far as any other (`upTo019`). */
export function levelIndent(pPr: XmlNode | undefined, level: number, upTo019 = false): { indentLeftPx: number; hangingPx: number } {
  const ind = pPr && el(pPr, "w:ind");
  const px = (...names: string[]): number | undefined => {
    const twips = names.map((n) => numAttr(ind, n)).find((v) => v !== undefined);
    return twips === undefined ? undefined : round2(twipsToPx(twips));
  };
  return { indentLeftPx: px("w:left", "w:start") ?? 24 + level * 24, hangingPx: px("w:hanging") ?? (upTo019 || !ind ? 18 : 0 - (px("w:firstLine") ?? 0)) };
}

/** The indent of a paragraph in a list, kept where the model can't say it: it has only what is
 *  added to that of the level. It holds as long as the paragraph is in this list, at this level. */
export const listPlace = (ref: { listId: string; level: number }): string => `<w:numPr><w:ilvl w:val="${ref.level}"/><w:numId w:val="${escapeAttr(ref.listId)}"/></w:numPr>`;

/** What a row says of itself instead of its table (w:tblPrEx), but for the lines, which are in
 *  its cells, and what the table says as well. */
export function carryExceptions(tr: XmlNode, tblPr: XmlNode | undefined): Carried | undefined {
  const own = el(tr, "w:tblPrEx");
  const same = new Set((tblPr ? children(tblPr) : []).map((c) => xmlOf(c, PLAIN)));
  const left = own ? children(own).filter((c) => !/^w:(?:tblBorders|tblPrExChange)$/.test(c.tagName) && !same.has(xmlOf(c, PLAIN))) : [];
  const xml = left.length > 0 ? xmlOf({ ...own!, children: left }, PLAIN) : undefined;
  return xml ? { "w:tblPrEx": xml } : undefined;
}

/** The cells of a row that continue one above, without what is in them: they count for how high
 *  the row is, and aren't in the model. Their lines say where one is off beside this row only. */
export function carryContinued(tr: XmlNode): Carried | undefined {
  const cells = els(tr, "w:tc").flatMap((tc) => {
    const merge = el(el(tc, "w:tcPr") ?? tc, "w:vMerge");
    if (!merge || (attr(merge, "w:val") ?? "continue") !== "continue") return [];
    const own = children(el(tc, "w:tcPr")!).filter((c) => /^w:(?:tcW|tcBorders|tcMar|vAlign)$/.test(c.tagName));
    const p = el(tc, "w:p");
    const mark = p && children(p).filter((c) => c.tagName === "w:pPr").map((c) => ({ ...c, children: children(c).filter((x) => /^w:(?:pStyle|keepNext|keepLines|spacing|ind|contextualSpacing|snapToGrid|jc|rPr)$/.test(x.tagName)) }));
    return [{ ...tc, attributes: {}, children: [{ ...tc, tagName: "w:tcPr", attributes: {}, children: own }, ...(p ? [{ ...p, attributes: {}, children: mark! }] : [])] }];
  });
  const xml = cells.length > 0 ? xmlOf({ ...tr, attributes: {}, children: cells }, PLAIN) : undefined;
  return xml ? { "w:tr": xml } : undefined;
}

/** Its w:ind, and what of the model it stands for. */
export function indentXml({ indentLeftPx: left, indentRightPx: right, indentFirstLinePx: first }: { indentLeftPx: number; indentRightPx: number; indentFirstLinePx: number }): string {
  const twips = (px: number): number => Math.round(px * 15);
  return `<w:ind w:left="${twips(left)}" w:right="${twips(right)}" ${first > 0 ? "w:firstLine" : "w:hanging"}="${Math.abs(twips(first))}"/>`;
}

/** The mark at the end of a paragraph without what is said about its changes: that is written by
 *  who writes those. */
export function carryParagraph(pPr: XmlNode | undefined): Carried | undefined {
  const { "w:rPr": _, ...carried } = carry(pPr, CARRY.pPr) ?? {};
  const mark = pPr && el(pPr, "w:rPr");
  const said = mark?.children.filter((c) => typeof c === "string" || !TRACKED.includes((c as XmlNode).tagName));
  const xml = mark && said!.length > 0 ? xmlOf({ ...mark, children: said! }, PLAIN) : undefined;
  if (xml) carried["w:rPr"] = xml;
  if (/^(?:distribute|thaiDistribute|\w+Kashida)$/.test(attr((pPr && el(pPr, "w:jc")) ?? EMPTY, "w:val") ?? "")) Object.assign(carried, carry(pPr, CARRY.spread));
  return Object.keys(carried).length > 0 ? carried : undefined;
}
const EMPTY: XmlNode = { tagName: "", attributes: {}, children: [] };
const TRACKED = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"];

/** w:settings without what the model has or what refers to notes that we write ourselves. */
export function carrySettings(root: XmlNode): Carried | undefined {
  const without = (tag: string, gone: readonly string[]): void => {
    const node = el(root, tag);
    if (!node) return;
    node.children = node.children.filter((c) => typeof c === "string" || !gone.includes((c as XmlNode).tagName));
    if (node.children.length === 0) root.children = root.children.filter((c) => c !== node);
  };
  without("w:compat", ["w:compatSetting", "w:doNotUseHTMLParagraphAutoSpacing"]);
  without("w:footnotePr", ["w:footnote"]);
  without("w:endnotePr", ["w:endnote"]);
  return carry(root, CARRY.settings);
}

// ---- whole parts ----

/** More than this is not kept: it is stored with the document and sent to everybody. */
const MAX_BYTES = 2_000_000;

/** Reads parts that only have to be written back, with what they refer to. One for the whole
 *  import, because the limit is for all of them together. */
export class PartReader {
  /** Whether something was left out. */
  dropped = false;
  private readonly types: { byPart: Map<string, string>; byExtension: Map<string, string> };
  private left = MAX_BYTES;
  constructor(private readonly archive: Archive) {
    const root = rootEl(parseXml(archive.text("[Content_Types].xml") ?? "<Types/>", "[Content_Types].xml"), "Types");
    const all = root ? children(root) : [];
    const of = (tag: string, key: string): Map<string, string> => new Map(all.filter((c) => c.tagName === tag).map((c) => [(attr(c, key) ?? "").toLowerCase(), attr(c, "ContentType") ?? ""]));
    this.types = { byPart: of("Override", "PartName"), byExtension: of("Default", "Extension") };
  }

  /** The part, or undefined if it or something it needs can't be kept. */
  read(path: string, relType: string): CarriedPart | undefined {
    const before = this.left;
    const part = this.part(path, relType, []);
    if (!part) {
      this.left = before; // what isn't kept takes no room
      this.dropped = true;
    }
    return part;
  }

  /** What an object's XML refers to, by relationship id. The XML is kept with it, so it takes room too. */
  readFor(xml: string, rels: Relationships): Record<string, CarriedPart> | undefined {
    const before = this.left;
    this.left -= xml.length;
    const parts: Record<string, CarriedPart> = {};
    let whole = this.left >= 0;
    for (const [, id] of whole ? xml.matchAll(/\br:[a-z]+="([^"]+)"/gi) : []) {
      const rel = rels.get(id!);
      const part = rel && !rel.external ? this.read(rel.target, rel.type) : undefined;
      if (part) parts[id!] = part;
      else {
        whole = false;
        break;
      }
    }
    if (whole) return parts;
    this.left = before;
    this.dropped = true;
    return undefined;
  }

  private part(path: string, relType: string, inside: readonly string[]): CarriedPart | undefined {
    const contentType = this.types.byPart.get(`/${path}`.toLowerCase()) ?? this.types.byExtension.get(path.slice(path.lastIndexOf(".") + 1).toLowerCase());
    if (!contentType || /macro|vba/i.test(contentType) || inside.includes(path) || inside.length > 4) return undefined;
    const bytes = this.archive.part(path);
    if (!bytes || bytes.byteLength > this.left) return undefined;
    this.left -= bytes.byteLength;
    const part: CarriedPart = { path, contentType, relType };
    if (/xml$/i.test(contentType)) part.text = this.archive.text(path)!;
    else part.base64 = bytesToBase64(bytes);
    const rels = this.relsOf(path);
    if (rels.size > 0) {
      part.parts = {};
      for (const rel of rels.values()) {
        const child = rel.external ? undefined : this.part(rel.target, rel.type, [...inside, path]);
        if (!child) return undefined;
        part.parts[rel.id] = child;
      }
    }
    return part;
  }

  relsOf(path: string): Relationships {
    const xml = this.archive.text(relsPartFor(path));
    return xml === undefined ? new Map() : parseRelationships(xml, path);
  }
}

/** The document's properties, what add-ins keep in it (Mendeley Cite), its custom XML, theme
 *  and the like. */
export function readParts(archive: Archive, documentRels: Relationships, reader: PartReader): CarriedPart[] {
  const packageRels = parseRelationships(archive.text("_rels/.rels") ?? "<Relationships/>", "");
  const kept = (rels: Relationships, kinds: string[]): CarriedPart[] =>
    [...rels.values()].flatMap((r) => (!r.external && kinds.includes(r.type.slice(r.type.lastIndexOf("/") + 1)) ? (reader.read(r.target, r.type) ?? []) : []));
  return [...kept(packageRels, ["core-properties", "extended-properties", "custom-properties", "webextensiontaskpanes"]), ...kept(documentRels, ["theme", "webSettings", "fontTable", "customXml"])];
}

/** What of a section is carried. Where its page numbers start is in the model, and so are
 *  roman numbers and letters; other formats aren't. */
export function carrySection(sectPr: XmlNode): Carried | undefined {
  const carried = carry(sectPr, CARRY.sectPr);
  const numbers = carried?.["w:pgNumType"]?.replace(/ w:start="[^"]*"| w:fmt="(?:lower|upper)(?:Roman|Letter)"/g, "");
  if (numbers === "<w:pgNumType/>") delete carried!["w:pgNumType"];
  else if (numbers) carried!["w:pgNumType"] = numbers;
  // The model has all kinds of break but one.
  if (!carried?.["w:type"]?.includes('"nextColumn"')) delete carried?.["w:type"];
  // The gutter widens a margin when a document is bound. It isn't laid out.
  const gutter = attr(el(sectPr, "w:pgMar") ?? sectPr, "w:gutter");
  const all = Number(gutter) > 0 ? { ...carried, "w:pgMar": `<w:pgMar w:gutter="${Math.round(Number(gutter))}"/>` } : carried;
  return all && Object.keys(all).length > 0 ? all : undefined;
}
