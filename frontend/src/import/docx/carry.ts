// Keeps what the model doesn't know (shared/model/carried.ts), so that the exporter can write
// it back (export/docx/carry.ts).
import { bytesToBase64, type Carried, type CarriedPart } from "@cw/shared";
import { parseRelationships, relsPartFor, type Relationships } from "./relationships";
import { attr, children, el, parseXml, rootEl, type XmlNode } from "./xml";
import type { Archive } from "./zip";

/** What is carried, by where it stands. Only elements that make sense on their own: none
 *  with a reference to something that may be gone or have another id later. */
export const CARRY = {
  pPr: ["w:framePr", "w:suppressOverlap", "w:textDirection", "w:textboxTightWrap", "w:cnfStyle"],
  tblPr: ["w:tblpPr", "w:tblCellSpacing"],
  trPr: ["w:cnfStyle", "w:jc", "w:tblCellSpacing"],
  sectPr: ["w:footnotePr", "w:endnotePr", "w:paperSrc", "w:pgNumType", "w:formProt", "w:vAlign", "w:type", "w:noEndnote", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid"],
  /** Only how wide the gutter is. */
  pgMar: ["w:pgMar"],
  sdtPr: ["w:id", "w:temporary", "w:dataBinding"],
  /** Of a table style, and of its borders. */
  tableStyle: ["w:tblInd", "w:tblCellMar"],
  tableStyleBorders: ["w:insideH", "w:insideV"],
  lvl: ["w:lvlRestart", "w:pStyle", "w:isLgl", "w:suff", "w:legacy", "w:lvlJc"],
  abstractNum: ["w:nsid", "w:multiLevelType", "w:tmpl"],
  style: ["w:aliases", "w:next", "w:link", "w:autoRedefine", "w:hidden", "w:uiPriority", "w:semiHidden", "w:unhideWhenUsed", "w:qFormat", "w:locked"],
  /** In a style's w:rPr, when it names its font by the theme rather than by name. */
  styleRun: ["w:rFonts"],
  styles: ["w:docDefaults", "w:latentStyles"],
  settings: [
    "w:view", "w:zoom", "w:mirrorMargins", "w:gutterAtTop", "w:hideSpellingErrors", "w:hideGrammaticalErrors", "w:documentProtection",
    "w:autoHyphenation", "w:consecutiveHyphenLimit", "w:hyphenationZone", "w:doNotHyphenateCaps", "w:defaultTableStyle",
    "w:bookFoldRevPrinting", "w:bookFoldPrinting", "w:bookFoldPrintingSheets", "w:noPunctuationKerning", "w:characterSpacingControl",
    "w:strictFirstAndLastChars", "w:updateFields", "w:docVars", "w:themeFontLang", "w:clrSchemeMapping", "w:decimalSymbol", "w:listSeparator",
  ],
} as const;

/** Which program wrote a file is said here. */
export const APP_PATH = "docProps/app.xml";
export const APPLICATION = "WordCanvas";
export const APP_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${APPLICATION}</Application></Properties>`;

/** The document variable that holds `Document.wordGoal`. */
export const WORD_GOAL_VAR = "WordCanvas.WordGoal";

const escapeText = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const escapeAttr = (s: string): string => escapeText(s).replace(/"/g, "&quot;").replace(/\n/g, "&#10;").replace(/\t/g, "&#9;");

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
const PLAIN: ReadonlySet<string> = new Set(["w"]);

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

/** The document's properties, its custom XML, theme and the like. */
export function readParts(archive: Archive, documentRels: Relationships, reader: PartReader): CarriedPart[] {
  const packageRels = parseRelationships(archive.text("_rels/.rels") ?? "<Relationships/>", "");
  const kept = (rels: Relationships, kinds: string[]): CarriedPart[] =>
    [...rels.values()].flatMap((r) => (!r.external && kinds.includes(r.type.slice(r.type.lastIndexOf("/") + 1)) ? (reader.read(r.target, r.type) ?? []) : []));
  return [...kept(packageRels, ["core-properties", "extended-properties", "custom-properties"]), ...kept(documentRels, ["theme", "webSettings", "fontTable", "customXml"])];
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
