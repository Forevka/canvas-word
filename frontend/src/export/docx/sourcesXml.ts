// Document.sources as the part that Word reads its sources from (import/docx/sources.ts).
import { CITATION_STYLES, citedTags, deriveCitations, knownStyle, own, sourcesOf, type CarriedPart, type CitationSettings, type CitationStyleId, type Document, type Source, type SourceName } from "@cw/shared";
import { BIBLIOGRAPHY_NS, carriedSources, HAS_ISBN, isSourcesPart, NAMES_A_THESIS, readNames, sourceXml, STAND_INS, WORD_TYPES } from "../../import/docx/sources";
import { children, parseXml } from "../../import/docx/xml";
import { escapeText, XML_DECL } from "./xmlWrite";

/** The files of Word's own styles. It has none for Vancouver and ДСТУ, so there the nearest one
 *  stands in: numbers in brackets, and its GOST. */
const WORD_STYLES: Record<CitationStyleId, { selectedStyle: string; styleName: string; version: string }> = {
  apa: { selectedStyle: "\\APASixthEditionOfficeOnline.xsl", styleName: "APA", version: "6" },
  mla: { selectedStyle: "\\MLASeventhEditionOfficeOnline.xsl", styleName: "MLA", version: "7" },
  chicago: { selectedStyle: "\\CHICAGO.XSL", styleName: "Chicago", version: "16" },
  harvard: { selectedStyle: "\\HarvardAnglia2008OfficeOnline.xsl", styleName: "Harvard - Anglia", version: "2008" },
  ieee: { selectedStyle: "\\IEEE2006OfficeOnline.xsl", styleName: "IEEE", version: "2006" },
  vancouver: { selectedStyle: "\\ISO690Nmerical.XSL", styleName: STAND_INS.vancouver!, version: "1987" },
  dstu: { selectedStyle: "\\GostName.XSL", styleName: STAND_INS.dstu!, version: "2003" },
};

/** Word wants a language with its country. */
const LOCALES: Record<string, string> = { en: "en-US", uk: "uk-UA", de: "de-DE", fr: "fr-FR", es: "es-ES", it: "it-IT", pl: "pl-PL", pt: "pt-PT", ru: "ru-RU" };

const attribute = (s: string): string => escapeText(String(s)).replace(/"/g, "&quot;");
const tag = (name: string, text: string | number | undefined): string => (text === undefined || text === "" ? "" : `<b:${name}>${escapeText(String(text))}</b:${name}>`);

function names(role: string, list: SourceName[] | undefined): string {
  if (!list?.length) return "";
  if (list.length === 1 && list[0]!.literal) return `<b:${role}>${tag("Corporate", list[0]!.literal)}</b:${role}>`;
  const people = list.map((n) => {
    const [first, ...middle] = (n.given ?? "").split(/\s+/);
    const last = n.literal ?? [n.family, n.suffix].filter(Boolean).join(", ");
    return `<b:Person>${tag("Last", last)}${tag("First", first)}${tag("Middle", middle.join(" "))}</b:Person>`;
  });
  return `<b:${role}><b:NameList>${people.join("")}</b:NameList></b:${role}>`;
}

/** An id that is the same each time the same source is written. */
function guidOf(text: string): string {
  let out = "";
  for (let i = 0; i < 4; i++) {
    let h = 0x811c9dc5 ^ i;
    for (const ch of text) h = Math.imul(h ^ ch.codePointAt(0)!, 0x01000193);
    out += (h >>> 0).toString(16).padStart(8, "0");
  }
  out = out.toUpperCase();
  return `{${out.slice(0, 8)}-${out.slice(8, 12)}-4${out.slice(13, 16)}-A${out.slice(17, 20)}-${out.slice(20, 32)}}`;
}

/** Carried elements, read and written anew: whoever can edit the document can say what they are. */
const carried = (s: Source): { name: string; xml: string; author?: SourceName[] | undefined }[] =>
  (s.carried ?? []).flatMap((xml) => {
    try {
      const [node, more] = parseXml(xml, "source");
      if (!node || more || !/^b:[A-Za-z]+$/.test(node.tagName)) return [];
      const role = node.tagName === "b:Author" ? children(node)[0] : undefined;
      return [{ name: node.tagName.slice(2), xml: sourceXml(node), ...(role ? { author: readNames(role) } : {}) }];
    } catch {
      return [];
    }
  });

function oneSource(s: Source, order: number | undefined): string {
  const kept = carried(s);
  const said = kept.find((k) => k.name === "SourceType")?.xml.replace(/<[^>]*>/g, "");
  const isOwn = said !== undefined && WORD_TYPES.some(([w, t]) => w === said && t === s.type);
  const wordType = isOwn ? said : s.type === "thesis" ? "Report" : s.type === "standard" || s.type === "law" ? "Misc" : WORD_TYPES.find(([, t]) => t === s.type)![0];
  const container = { chapter: "BookTitle", article: wordType === "ArticleInAPeriodical" ? "PeriodicalTitle" : "JournalName", conference: "ConferenceName", webpage: "InternetSiteTitle" }[s.type as string] ?? "PublicationTitle";
  const publisher = s.type === "thesis" ? "Institution" : s.type === "webpage" ? "ProductionCompany" : "Publisher";
  // A film's director stands in its own place, and not a second time as the author.
  const elsewhere = kept.some((k) => k.author && JSON.stringify(k.author) === JSON.stringify(s.author));
  const roles = kept.filter((k) => k.name === "Author").map((k) => k.xml.replace(/^<b:Author>|<\/b:Author>$/g, "")).join("");
  const people = names("Author", elsewhere ? undefined : s.author) + names("Editor", s.editor) + names("Translator", s.translator) + roles;
  const fields: [string, string | number | undefined][] = [
    ["Title", s.title], [container, s.containerTitle], [publisher, s.publisher], ["City", s.publisherPlace],
    ["Year", s.year], ["Month", s.month], ["Day", s.day], ["Volume", s.volume], ["Issue", s.issue], ["Pages", s.pages], ["Edition", s.edition],
    ["StandardNumber", s.ISBN && !HAS_ISBN.has(s.type) ? `ISBN ${s.ISBN}` : (s.ISBN ?? s.number)], ["DOI", s.DOI], ["URL", s.URL],
    ["YearAccessed", s.accessed?.year], ["MonthAccessed", s.accessed?.month], ["DayAccessed", s.accessed?.day],
    ["ThesisType", s.type === "thesis" || s.type === "report" ? s.genre : undefined],
    ["Medium", s.type === "thesis" && !NAMES_A_THESIS.test(s.genre ?? "") ? "Thesis" : wordType !== "Misc" ? undefined : s.type === "standard" ? "Standard" : s.type === "law" ? "Law" : undefined],
    ["Type", s.type === "standard" || s.type === "law" ? s.genre : undefined],
    ["LCID", s.language && (own(LOCALES, s.language.toLowerCase()) ?? s.language)],
  ];
  const written = new Set(["SourceType", "Author", ...fields.flatMap(([name, v]) => (v === undefined || v === "" ? [] : [name]))]);
  return `<b:Source>${tag("Tag", s.tag)}${tag("SourceType", wordType)}${tag("Guid", s.guid ?? guidOf(s.tag))}${people ? `<b:Author>${people}</b:Author>` : ""}` +
    `${fields.map(([name, v]) => tag(name, v)).join("")}${kept.filter((k) => !written.has(k.name)).map((k) => k.xml).join("")}${tag("RefOrder", order)}</b:Source>`;
}

/** What Word has to be told about the style. */
const styleOf = (settings: CitationSettings | undefined): { selectedStyle: string; styleName?: string; version?: string } => 
  typeof settings?.word?.selectedStyle === "string" ? settings.word : WORD_STYLES[knownStyle(settings?.style)];

/** The place of each cited source: its number in the list, or when it is cited first. */
function orderOf(doc: Document): Map<string, number> {
  const { order, style, entries } = deriveCitations(doc);
  const numbered = CITATION_STYLES.find((s) => s.id === style)!.numbered;
  const cited = citedTags(doc);
  const at = new Map(entries.map((e, i) => [e.tag, i]));
  const listed = numbered && order === "alphabet" ? cited.filter((t) => at.has(t)).sort((a, b) => at.get(a)! - at.get(b)!) : cited;
  return new Map(listed.map((t, i) => [t, i + 1]));
}

/** The document's other parts, with its sources as one of them. */
export function partsWithSources(doc: Document): readonly CarriedPart[] {
  const own = sourcesOf(doc);
  if (own.size === 0 && !doc.citationSettings) return doc.parts ?? [];
  const before = carriedSources(doc.parts ?? [], own);
  const sources = [...own.values(), ...before.sources];
  // Its number in a numbered style. Word counts anew when it updates its fields, as the sources are cited.
  const order = orderOf(doc);
  const { selectedStyle, styleName, version } = styleOf(doc.citationSettings ?? before.settings);
  const text = `${XML_DECL}<b:Sources xmlns:b="${BIBLIOGRAPHY_NS}" xmlns="${BIBLIOGRAPHY_NS}" SelectedStyle="${attribute(selectedStyle)}"` +
    `${styleName ? ` StyleName="${attribute(styleName)}"` : ""}${version ? ` Version="${attribute(version)}"` : ""}>` +
    `${sources.map((s) => oneSource(s, order.get(s.tag))).join("")}</b:Sources>`;
  const properties = `${XML_DECL}<ds:datastoreItem ds:itemID="${guidOf(text)}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">` +
    `<ds:schemaRefs><ds:schemaRef ds:uri="${BIBLIOGRAPHY_NS}"/></ds:schemaRefs></ds:datastoreItem>`;
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";
  return [...(doc.parts ?? []).filter((p) => !isSourcesPart(p)), {
    path: "customXml/item1.xml", contentType: "application/xml", relType: rel, text,
    parts: { rId1: { path: "customXml/itemProps1.xml", contentType: "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", relType: `${rel}Props`, text: properties } },
  }];
}
