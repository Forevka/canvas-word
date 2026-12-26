// How much of a Word file survives being opened and saved. Every element of the original
// counts, with its attributes, except what carries no meaning (revision ids, spelling marks).
// What is missing from the file we write is listed by name, so the figure says what to fix.
//
// It is stricter than looking at the pages: something written in another way than Word wrote
// it counts as lost, even if it looks the same.
import { strFromU8, strToU8, unzipSync } from "fflate";
import { attr, children, parseXml, type XmlNode } from "../import/docx/xml";

export interface Score {
  /** Elements in the original that count, and those still there. */
  total: number;
  kept: number;
  /** What is lost: "styles w:qFormat" and how often. */
  lost: Map<string, number>;
  /** The same with their attributes, and what is there instead. */
  detail: Map<string, string[]>;
}

/** Without meaning for whoever reads or edits the document. */
const NOISE = new Set([
  "w:proofErr", "w:lastRenderedPageBreak", "w:rsids", "w:rsid", "w:proofState", "w:bookmarkEnd", "w:noProof", "w:lang", "w:webHidden",
  "w:rsidRoot", "w:softHyphen", "w:nsid", "w:tmpl", "w:sdtEndPr", "m:mathPr", "w:shapeDefaults", "w:hdrShapeDefaults",
]);
const NOISY_ATTRIBUTE = /^(?:w:rsid|w14:(?:paraId|textId)|wp14:|xmlns|mc:|r:|w:id$|id$|w:abstractNumId$|w:numId$|dist[TBLR]$|xml:space|w:tplc|w15:|w:tentative|w:customStyle|w:orient|w:history$)/;
/** Elements that only hold others. */
const CONTAINERS = /^w:(?:p|r|pPr|rPr|tbl|tr|tc|tblPr|trPr|tcPr|sectPr|tblGrid|body|document|styles|style|numbering|lvl|abstractNum|num|settings|hdr|ftr|drawing|rPrDefault|pPrDefault|docDefaults|sdtContent|compat|fldSimple)$/;
/** The same as not saying anything. */
const DEFAULTS = new Set(["w:defaultTabStop\tw:val=36", "w:cols\tw:space=35", "wp:cNvGraphicFramePr\t", "wp:effectExtent\tb=0 l=0 r=0 t=0"]);
/** `<w:b/>` and `<w:b w:val="1"/>` say the same. */
const SWITCHES = new Set(["b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "keepNext", "keepLines", "contextualSpacing", "widowControl"].map((t) => `w:${t}`));
/** Said in one way only: a value that is on, no colour, no space. */
const plain = (tag: string, name: string, value: string): string | null =>
  SWITCHES.has(tag) && name === "w:val" && ["1", "true", "on"].includes(value) ? null
  : name === "w:space" && value === "0" ? null
  : name === "w:color" && value === "auto" ? "000000" : value.toLowerCase();
/** Values that round a little on the way. */
const near = (v: string): string => (/^-?\d+(?:\.\d+)?$/.test(v) && Math.abs(Number(v)) > 40 ? String(Math.round(Number(v) / 20)) : v);

const TEXT = new Set(["w:t", "w:instrText", "w:delText"]);
const kindOf = (part: string): string => part.replace(/^word\//, "").replace(/\d*\.xml$/, "").replace(/^(?:theme|charts|customXml|docProps)\/.*/, (m) => m.split("/")[0]!);

/** Short for some content, to tell whether it is the same. */
function hash(data: Uint8Array): string {
  let h = 0x811c9dc5;
  for (const b of data) h = Math.imul(h ^ b, 0x01000193);
  return (h >>> 0).toString(16);
}

/** Everything that counts in a file, and how often. Text counts by its words, however they are
 *  divided into runs. */
function facts(bytes: Uint8Array): Map<string, number> {
  const out = new Map<string, number>();
  const add = (key: string, n = 1): void => void out.set(key, (out.get(key) ?? 0) + n);
  for (const [name, data] of Object.entries(unzipSync(bytes))) {
    if (name.endsWith("/")) continue;
    if (!/\.xml$/.test(name) || name === "[Content_Types].xml") {
      if (!/\.rels$|\[Content_Types\]|thumbnail/.test(name)) add(`${kindOf(name).replace(/\/.*/, "")} (file)\t${hash(data)}`);
      continue;
    }
    const kind = kindOf(name);
    // Of parts that are passed on as they are, one fact says enough. Only which program
    // wrote the file is said anew.
    if (!/^(?:document|styles|numbering|settings|header|footer|footnotes|endnotes)$/.test(kind)) {
      add(`${kind} (part)\t${name} ${hash(strToU8(strFromU8(data).replace(/^\ufeff?<\?xml[^>]*\?>\s*|<Application>[^<]*<\/Application>/g, "")))}`);
      continue;
    }
    let text = "";
    const walk = (node: XmlNode): void => {
      for (const c of children(node)) {
        if (NOISE.has(c.tagName)) continue;
        if (c.tagName === "w:fldSimple") {
          // The short way to write a field; count it like the long one.
          for (const t of ["begin", "separate", "end"]) add(`${kind} w:fldChar\tw:fldCharType=${t}`);
          text += ` ${attr(c, "w:instr") ?? ""} `;
          walk(c);
        } else if (TEXT.has(c.tagName)) text += c.tagName === "w:instrText" ? ` ${c.children.join("")} ` : c.children.join("");
        else {
          if (!CONTAINERS.test(c.tagName)) {
            const attrs = Object.keys(c.attributes).filter((a) => !NOISY_ATTRIBUTE.test(a)).sort().flatMap((a) => { const v = plain(c.tagName, a, attr(c, a) ?? ""); return v === null ? [] : [`${a}=${near(v)}`]; }).join(" ");
            if (!DEFAULTS.has(`${c.tagName}\t${attrs}`)) add(`${kind} ${c.tagName}\t${attrs}`);
          }
          walk(c);
          if (c.tagName === "w:p") text += "\n";
        }
      }
    };
    for (const root of parseXml(strFromU8(data), name)) walk(root);
    for (const word of text.split(/\s+/)) if (word) add(`${kind} text\t${word}`);
  }
  return out;
}

const isText = (key: string): boolean => key.includes(" text\t");

export function score(original: Uint8Array, saved: Uint8Array): Score {
  const [before, after] = [facts(original), facts(saved)];
  // Whether a value or the whole element is gone: an element that is still there with other
  // attributes counts half.
  const spare = new Map<string, number>();
  const name = (key: string): string => key.split("\t")[0]!;
  for (const [key, n] of after) spare.set(name(key), (spare.get(name(key)) ?? 0) + Math.max(0, n - (before.get(key) ?? 0)));
  const words = new Map<string, number>();
  for (const [key, n] of before) if (isText(key)) words.set(name(key), (words.get(name(key)) ?? 0) + n);
  const s: Score = { total: 0, kept: 0, lost: new Map(), detail: new Map() };
  for (const [key, n] of before) {
    // A document's text is one thing that has to be right, not thousands.
    const weight = isText(key) ? 20 / words.get(name(key))! : 1;
    const have = Math.min(n, after.get(key) ?? 0);
    const missing = n - have;
    s.total += n * weight;
    s.kept += have * weight;
    if (missing === 0) continue;
    // Another word, or another chart, is not half right.
    const other = isText(key) || /\((?:part|file)\)$/.test(name(key)) ? 0 : Math.min(missing, spare.get(name(key)) ?? 0);
    spare.set(name(key), (spare.get(name(key)) ?? 0) - other);
    s.kept += (other * weight) / 2;
    s.lost.set(name(key), (s.lost.get(name(key)) ?? 0) + (missing - other / 2) * weight);
    s.detail.set(key, [...after.keys()].filter((k) => name(k) === name(key) && (after.get(k) ?? 0) > (before.get(k) ?? 0)).map((k) => k.split("\t")[1] ?? ""));
  }
  return s;
}
export const percent = (s: Pick<Score, "kept" | "total">): number => (s.total === 0 ? 100 : (100 * s.kept) / s.total);
