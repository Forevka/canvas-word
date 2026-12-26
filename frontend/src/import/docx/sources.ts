// The sources of a Word document: a part of its custom XML that Word knows by its namespace
// (b:Sources). They become Document.sources; export/docx/sourcesXml.ts writes them back.
import { DEFAULT_CITATION_STYLE, makeTag, own, type CarriedPart, type CitationSettings, type CitationStyleId, type Source, type SourceName, type SourceType } from "@cw/shared";
import type { Relationships } from "./relationships";
import { attr, children, parseXml, textOf, type XmlNode } from "./xml";
import type { Archive } from "./zip";

export const BIBLIOGRAPHY_NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";

/** The tag on a bibliography of ours that lists only what is cited; Word's lists all it has. */
export const CITED_ONLY = "cited-only";

/** Whether a part is Word's list of sources. */
export const isSourcesPart = (part: CarriedPart): boolean => part.text !== undefined && part.path.startsWith("customXml/") && part.text.includes(BIBLIOGRAPHY_NS) && !!rootOf(part.text);

const local = (name: string): string => name.slice(name.indexOf(":") + 1);
function rootOf(xml: string): XmlNode | undefined {
  try {
    return parseXml(xml, "sources").find((n) => local(n.tagName) === "Sources");
  } catch {
    return undefined;
  }
}
const child = (n: XmlNode, name: string): XmlNode | undefined => children(n).find((c) => local(c.tagName) === name);

const escape = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
/** An element as Word writes it, whatever prefix it came with. Word's own are three deep. */
export function sourceXml(n: XmlNode, depth = 0): string {
  const kids = depth < 20 ? children(n) : [];
  const inner = kids.length ? kids.map((k) => sourceXml(k, depth + 1)).join("") : escape(textOf(n));
  return `<b:${local(n.tagName)}>${inner}</b:${local(n.tagName)}>`;
}

/** What Word calls each kind. The first of a kind is what is written for one of our own. */
export const WORD_TYPES: readonly (readonly [string, SourceType])[] = [
  ["Book", "book"], ["BookSection", "chapter"], ["JournalArticle", "article"], ["ArticleInAPeriodical", "article"], ["ConferenceProceedings", "conference"],
  ["Report", "report"], ["InternetSite", "webpage"], ["DocumentFromInternetSite", "webpage"], ["Misc", "other"], ["ElectronicSource", "other"], ["Case", "law"],
  ["Patent", "other"], ["SoundRecording", "other"], ["Performance", "other"], ["Art", "other"], ["Film", "other"], ["Interview", "other"],
];

/** What a thesis is called by, where the file doesn't say that it is one (Medium). */
export const NAMES_A_THESIS = /thes[ie]s|dissertation|дисертац|диплом/i;

const LANGUAGES: Record<string, string> = {
  "1033": "en-US", "2057": "en-GB", "1058": "uk-UA", "1031": "de-DE", "1036": "fr-FR", "3082": "es-ES", "1040": "it-IT", "1045": "pl-PL", "1046": "pt-BR", "2070": "pt-PT", "1049": "ru-RU",
};
const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
const monthOf = (t: string | undefined): number | undefined => {
  const n = Number(t) || MONTHS.findIndex((m) => (t ?? "").toLowerCase().startsWith(m)) + 1;
  return Number.isInteger(n) && n >= 1 && n <= 12 ? n : undefined;
};
const dayOf = (t: string | undefined): number | undefined => (/^\d{1,2}$/.test(t ?? "") && Number(t) >= 1 && Number(t) <= 31 ? Number(t) : undefined);

export function readNames(role: XmlNode | undefined): SourceName[] | undefined {
  if (!role) return undefined;
  const organisation = child(role, "Corporate");
  if (organisation && textOf(organisation).trim()) return [{ literal: textOf(organisation).trim() }];
  const list = child(role, "NameList");
  const names = (list ? children(list) : []).flatMap((p): SourceName[] => {
    const part = (n: string): string => (child(p, n) ? textOf(child(p, n)!).trim() : "");
    const [, family, suffix] = /^(.*?),\s*(Jr\.?|Sr\.?|[IVX]+|\d+(?:st|nd|rd|th))$/.exec(part("Last")) ?? [, part("Last"), ""];
    const given = `${part("First")} ${part("Middle")}`.trim();
    if (!family && !given) return [];
    return [{ ...(family ? { family } : {}), ...(given ? { given } : {}), ...(suffix ? { suffix } : {}) }];
  });
  return names.length ? names : undefined;
}

/** Where Word's standard number is an ISBN without saying so. */
export const HAS_ISBN: ReadonlySet<SourceType> = new Set(["book", "chapter", "conference"]);

/** Who made it, where Word has a word of its own for them. */
const MAKERS = ["Artist", "Composer", "Performer", "Director", "ProducerName", "Writer", "Interviewee", "Inventor"];

function readSource(node: XmlNode, used: Map<string, Source>): Source | undefined {
  const fields = new Map<string, string>();
  const people = new Map<string, XmlNode>();
  const rest = new Map<string, XmlNode>();
  for (const c of children(node)) {
    const name = local(c.tagName);
    if (name === "Author") for (const role of children(c)) people.set(local(role.tagName), role);
    else if (textOf(c).trim()) {
      fields.set(name, textOf(c).trim());
      rest.set(name, c);
    }
  }
  const take = (name: string): string | undefined => {
    rest.delete(name);
    return fields.get(name);
  };
  const wordType = fields.get("SourceType") ?? "Misc";
  let type: SourceType = WORD_TYPES.find(([w]) => w === wordType)?.[1] ?? "other";
  const carried: string[] = [];
  if (WORD_TYPES.find(([, t]) => t === type)?.[0] !== wordType) carried.push(`<b:SourceType>${escape(wordType)}</b:SourceType>`);
  rest.delete("SourceType");

  let genre: string | undefined;
  if (wordType === "Report") {
    genre = take("ThesisType");
    if (fields.get("Medium") === "Thesis") {
      type = "thesis";
      rest.delete("Medium");
    } else if (genre && NAMES_A_THESIS.test(genre)) type = "thesis";
  } else if (wordType === "Misc") {
    // Word has no kind of its own for these: sourcesXml.ts says it here.
    const medium = fields.get("Medium");
    if (medium === "Standard") type = "standard";
    if (medium === "Law") type = "law";
    if (type !== "other") {
      rest.delete("Medium");
      genre = take("Type");
    }
  }
  const container = { chapter: "BookTitle", article: fields.has("JournalName") ? "JournalName" : "PeriodicalTitle", conference: "ConferenceName", webpage: "InternetSiteTitle" }[type as string] ?? "PublicationTitle";
  const publisher = type === "thesis" ? ["Institution", "Publisher"] : type === "webpage" ? ["ProductionCompany", "Publisher"] : ["Publisher", "Institution"];
  const by = publisher.find((p) => fields.has(p));

  const out: Source = { tag: "", type };
  const set = <K extends keyof Source>(key: K, value: Source[K] | undefined): void => {
    if (value !== undefined && value !== "") out[key] = value;
  };
  set("title", take("Title") ?? (type === "webpage" ? fields.get("InternetSiteTitle") : undefined));
  const maker = MAKERS.find((m) => people.has(m));
  set("author", readNames(people.get("Author")) ?? (type === "other" ? readNames(people.get(maker ?? "")) : undefined));
  set("editor", readNames(people.get("Editor")));
  set("translator", readNames(people.get("Translator")));
  set("containerTitle", take(container));
  if (by) set("publisher", take(by));
  set("publisherPlace", take("City"));
  set("year", take("Year"));
  const month = monthOf(fields.get("Month"));
  if (month) {
    set("month", month);
    take("Month");
    const day = dayOf(fields.get("Day"));
    if (day) {
      set("day", day);
      take("Day");
    }
  }
  set("volume", take("Volume"));
  set("issue", take("Issue"));
  set("pages", take("Pages"));
  set("edition", take("Edition"));
  set("DOI", take("DOI"));
  set("URL", take("URL"));
  set("genre", genre);
  const number = fields.get("StandardNumber");
  if (number) {
    if (/^(doi:?\s*)?10\.\d{4,}\//i.test(number) && !out.DOI) set("DOI", number.replace(/^doi:?\s*/i, ""));
    else if (HAS_ISBN.has(type) || /^ISBN\b/i.test(number)) set("ISBN", number.replace(/^ISBN:?\s*/i, ""));
    else if (!/^(ISSN:?\s*)?\d{4}-\d{3}[\dX]$/i.test(number)) set("number", number);
    if (out.DOI || out.ISBN || out.number) take("StandardNumber");
  }
  const [year, m, day] = [take("YearAccessed"), monthOf(fields.get("MonthAccessed")), dayOf(fields.get("DayAccessed"))];
  if (year) {
    out.accessed = { year, ...(m ? { month: m, ...(day ? { day } : {}) } : {}) };
    take("MonthAccessed");
    take("DayAccessed");
  }
  const lcid = fields.get("LCID");
  const language = lcid && (own(LANGUAGES, lcid) ?? (/^[a-z]{2,3}(-|$)/i.test(lcid) ? lcid : undefined));
  if (language || lcid === "0") take("LCID");
  set("language", language);
  set("guid", take("Guid"));
  take("RefOrder"); // where it was cited, which the text says
  const tag = take("Tag");
  for (const [role, xml] of people) if (!["Author", "Editor", "Translator"].includes(role)) carried.push(`<b:Author>${sourceXml(xml)}</b:Author>`);
  for (const xml of rest.values()) carried.push(sourceXml(xml));
  if (carried.length) out.carried = carried;
  out.tag = tag && !used.has(tag) ? tag : makeTag(out, used);
  // Word's placeholders have nothing but their tag, and are cited.
  return tag || out.title || out.author || out.URL || carried.length ? out : undefined;
}

/** Word's styles by the name of the file that makes them. */
const STYLES: readonly (readonly [RegExp, CitationStyleId])[] = [
  // Its GOST cites by name. That of ours cites by number.
  [/^apa/i, "apa"], [/^mla/i, "mla"], [/^(chicago|turabian)/i, "chicago"], [/^(harvard|iso690(?!nm))/i, "harvard"], [/^(ieee|iso690nm|gb|sist)/i, "ieee"], [/^gost/i, "harvard"],
];
/** The names that ours have in Word, where another style stands in for them. */
export const STAND_INS: Partial<Record<CitationStyleId, string>> = { vancouver: "Vancouver", dstu: "ДСТУ 8302:2015" };

function readSettings(root: XmlNode): CitationSettings | undefined {
  const selectedStyle = attr(root, "SelectedStyle");
  if (!selectedStyle) return undefined;
  const styleName = attr(root, "StyleName");
  const version = attr(root, "Version");
  const own = Object.entries(STAND_INS).find(([, name]) => name === styleName)?.[0] as CitationStyleId | undefined;
  // A style that a university made is shown as the usual one here, and stays that of the file.
  const style = own ?? STYLES.find(([file]) => file.test(selectedStyle.replace(/^.*[\\/]/, "")))?.[1] ?? DEFAULT_CITATION_STYLE;
  return { style, word: { selectedStyle, ...(styleName ? { styleName } : {}), ...(version ? { version } : {}) } };
}

export interface ReadSources {
  sources: Record<string, Source>;
  settings?: CitationSettings;
  /** The document's relationships without those that lead to its sources, which are not to be
   *  carried as well. An empty list of sources, which most Word files have, is. */
  others: Relationships;
}

/** Adds the sources of a list to those there are, but none that another list had. Returns
 *  whether there were any. */
function addSources(root: XmlNode, used: Map<string, Source>): boolean {
  let any = false;
  const before = new Map(used);
  const guids = new Set([...before.values()].flatMap((s) => s.guid ?? []));
  const same = (a: Source, b: Source): boolean => (a.guid ?? b.guid) === undefined && JSON.stringify({ ...a, tag: "" }) === JSON.stringify({ ...b, tag: "" });
  for (const node of children(root)) {
    const s = local(node.tagName) === "Source" ? readSource(node, used) : undefined;
    if (!s) continue;
    any = true;
    const twin = before.get(textOf(child(node, "Tag") ?? node).trim());
    if ((s.guid !== undefined && guids.has(s.guid)) || (twin && same(twin, s))) continue;
    used.set(s.tag, s);
  }
  return any;
}

/** Word's lists in a document that a version stored which only carried them. */
export function carriedSources(parts: readonly CarriedPart[], have: ReadonlyMap<string, Source>): { sources: Source[]; settings?: CitationSettings } {
  const used = new Map(have);
  let settings: CitationSettings | undefined;
  for (const part of parts) {
    const root = isSourcesPart(part) ? rootOf(part.text!) : undefined;
    if (!root) continue;
    addSources(root, used);
    settings ??= readSettings(root);
  }
  return { sources: [...used.values()].filter((s) => !have.has(s.tag)), ...(settings ? { settings } : {}) };
}

export function readSources(archive: Archive, rels: Relationships): ReadSources {
  const used = new Map<string, Source>();
  let settings: CitationSettings | undefined;
  const others: Relationships = new Map(rels);
  for (const [id, rel] of rels) {
    const xml = !rel.external && rel.type.endsWith("/customXml") ? archive.text(rel.target) : undefined;
    const root = xml?.includes(BIBLIOGRAPHY_NS) ? rootOf(xml) : undefined;
    if (!root) continue;
    if (!addSources(root, used)) continue;
    settings ??= readSettings(root);
    others.delete(id);
  }
  return { sources: Object.fromEntries(used), ...(settings ? { settings } : {}), others };
}
