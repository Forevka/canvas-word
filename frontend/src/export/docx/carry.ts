// Writes back what the importer kept without understanding it (import/docx/carry.ts).
import { strFromU8 } from "fflate";
import { base64ToBytes, CARRIED_OBJECT, nameReachingField, type Carried, type CarriedObject, type CarriedPart } from "@cw/shared";
import { CARRY, PLAIN, xmlOf } from "../../import/docx/carry";
import { parseXml } from "../../import/docx/xml";
import type { RelManager } from "./relationships";
import { WML_NS } from "./xmlWrite";

const ROOT: ReadonlySet<string> = new Set(Object.keys(WML_NS).flatMap((k) => (k.startsWith("xmlns:") ? [k.slice("xmlns:".length)] : [])));

/** The model may come from anybody who can edit the document, so what it says is XML is read
 *  and written anew: one element, of the kind expected here. */
function clean(xml: string, tag: string, known: ReadonlySet<string>): string | undefined {
  try {
    const nodes = parseXml(xml, tag);
    return nodes.length === 1 && nodes[0]!.tagName === tag ? xmlOf(nodes[0]!, known) : undefined;
  } catch {
    return undefined;
  }
}

/** The carried elements that may stand here, one string each. */
export const carriedXml = (carried: Carried | undefined, place: keyof typeof CARRY): string[] =>
  carried ? CARRY[place].flatMap((tag) => (typeof carried[tag] === "string" ? (clean(carried[tag], tag, PLAIN) ?? []) : [])) : [];

const NAME = "[^\\s<>/=&'\"!?\\d.-][^\\s<>/=&'\"!?]*";
const TOKEN = new RegExp(`<!--(?:(?!--)[^])*-->|<\\?[^]*?\\?>|<!\\[CDATA\\[[^]*?\\]\\]>|<(/?)(${NAME})((?:\\s+${NAME}\\s*=\\s*(?:"[^"<]*"|'[^'<]*'))*)\\s*(/?)>`, "g");
/** An & that isn't one of the few entities every XML reader knows, or a character by number. */
const STRAY = /&(?!(?:amp|lt|gt|quot|apos|#\d{1,7}|#x[\da-f]{1,6});)/i;

/** One element, everything closed that was opened, nothing left over, no attribute twice, and
 *  no DTD. */
export function isWellFormed(xml: string): boolean {
  const open: string[] = [];
  let [roots, end] = [0, 0];
  for (const m of xml.matchAll(TOKEN)) {
    const between = xml.slice(end, m.index);
    if (between.includes("<") || STRAY.test(between) || (open.length === 0 && between.trim().replace("\ufeff", ""))) return false;
    end = m.index + m[0].length;
    const [, closing, name, attributes, empty] = m;
    if (name === undefined) {
      if (open.length === 0 && m[0].startsWith("<![CDATA[")) return false;
      continue;
    }
    if (closing) {
      if (attributes || empty || open.pop() !== name) return false;
      continue;
    }
    if (open.length === 0 && ++roots > 1) return false;
    const names = [...attributes!.matchAll(/([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g)];
    if (new Set(names.map((a) => a[1])).size < names.length || names.some((a) => STRAY.test(a[2]!))) return false;
    if (!empty) open.push(name);
  }
  return roots === 1 && open.length === 0 && xml.slice(end).trim() === "";
}

const PATH = /^(?:word|docProps|customXml)\/(?:[\w-]+\/)*[\w. -]+$/;

/** Adds whole parts to the file, and what they refer to. */
export class PartWriter {
  private readonly written = new Map<CarriedPart, string>();
  constructor(
    private readonly files: Record<string, string | Uint8Array>,
    private readonly overrides: [string, string][],
    /** Whether the exporter uses this name itself. */
    private readonly reserved: (path: string) => boolean,
  ) {}

  /** Returns where it is now, or undefined if it can't be written. */
  add(part: CarriedPart, depth = 0): string | undefined {
    const before = this.written.get(part);
    if (before) return before;
    if (depth > 5 || typeof part.path !== "string" || !PATH.test(part.path) || part.path.includes("..") || /macro|vba/i.test(part.contentType)) return undefined;
    if (!/^[a-z][a-z\d+.-]*:/i.test(part.relType)) return undefined; // Word wants a URI
    const path = this.free(part.path);
    // What is in it is nobody's business here, but a part that isn't XML makes Word refuse
    // the whole file.
    const content = part.text ?? base64ToBytes(part.base64 ?? "");
    if (/xml$/i.test(part.contentType) && !isWellFormed(typeof content === "string" ? content : strFromU8(content))) return undefined;
    this.written.set(part, path);
    this.files[path] = content;
    this.overrides.push([`/${path}`, part.contentType]);
    const rels: string[] = [];
    for (const [id, child] of Object.entries(part.parts ?? {})) {
      const target = this.add(child, depth + 1);
      if (target) rels.push(`<Relationship Id="${esc(id)}" Type="${esc(child.relType)}" Target="/${esc(target)}"/>`);
    }
    if (rels.length > 0) {
      const slash = path.lastIndexOf("/");
      this.files[`${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`] =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`;
    }
    return path;
  }

  private free(path: string): string {
    const dot = path.lastIndexOf(".");
    for (let i = 0; ; i++) {
      const name = i === 0 ? path : `${path.slice(0, dot)}_${i}${path.slice(dot)}`;
      if (!(name in this.files) && !this.reserved(name)) return name;
    }
  }
}
const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** What the exporter writes itself. */
export const OWN_PARTS: ReadonlySet<string> = new Set(["document", "styles", "numbering", "settings", "footnotes", "endnotes", "comments", "commentsExtended"].map((n) => `word/${n}.xml`));

/** A chart or the like: the drawing that its paragraph has. */
export function objectXml(data: unknown, { rels, parts: writer, nextId, seenDrawingIds }: { rels: RelManager; parts?: PartWriter; nextId: () => number; seenDrawingIds: Set<string> }): string | undefined {
  if (!writer) return undefined;
  const o = data as CarriedObject;
  let xml = typeof o?.xml === "string" ? clean(o.xml, "w:drawing", ROOT) : undefined;
  if (!xml) return undefined;
  // Text in it has its fields as Word wrote them, or as somebody else did.
  const said = [...xml.matchAll(/<(?:[^\s<>/:]+:)?(?:instrText|delInstrText)\b[^>]*>([^<]*)|\s(?:[^\s<>/:=]+:)?instr="([^"]*)"/g)].map((m) => m[1] ?? ` ${m[2]} `).join("");
  if (nameReachingField(said)) xml = xml.replace(/<((?:[^\s<>/:]+:)?(?:fldChar|instrText|delInstrText))\b[^>]*?(?:\/>|>[^]*?<\/\1>)|<\/?(?:[^\s<>/:]+:)?fldSimple\b[^>]*>/g, "");
  const ids = new Map<string, string>();
  for (const [id, part] of Object.entries(o.parts ?? {})) {
    const path = writer.add(part);
    if (!path) return undefined;
    ids.set(id, rels.add(part.relType, `/${path}`));
  }
  // All references get their new ids, and there must be none without.
  let missing = false;
  xml = xml.replace(/(\br:[A-Za-z]+=")([^"]*)(")/g, (_, a: string, id: string, b: string) => ((missing ||= !ids.has(id)), a + (ids.get(id) ?? "") + b));
  if (missing) return undefined;
  // Each drawing in a document has a number of its own, also after it was copied.
  xml = xml.replace(/(<wp:docPr\b[^>]*?\sid=")[^"]*(")/g, (_, a: string, b: string) => a + nextId() + b);
  xml = xml.replace(/ wp14:anchorId="([^"]*)"/g, (all, id: string) => (seenDrawingIds.has(id) ? "" : (seenDrawingIds.add(id), all)));
  return xml;
}
export { CARRIED_OBJECT };
