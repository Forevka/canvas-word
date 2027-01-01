// Public types for @forevka/wordcanvas/citations: sources (books, articles, web pages) and how
// they are cited, without the editor. Reads BibTeX, RIS and CSL-JSON, and formats citations and
// lists of sources. Runs in the browser and on Node, and makes no requests.

export type SourceType =
  | "book"
  | "chapter"
  | "article"
  | "conference"
  | "thesis"
  | "report"
  | "webpage"
  | "standard"
  | "law"
  | "other";

export const SOURCE_TYPES: readonly SourceType[];

/** A person by family and given name, or an organisation (or a name that can't be split) as
 *  `literal`. */
export interface SourceName {
  family?: string;
  given?: string;
  /** "Jr.", "III". */
  suffix?: string;
  literal?: string;
}

export interface SourceDate {
  year?: string;
  month?: number;
  day?: number;
}

export interface Source {
  /** What citations refer to it by, unique in the document: "Smith2020". */
  tag: string;
  type: SourceType;
  title?: string;
  author?: SourceName[];
  editor?: SourceName[];
  translator?: SourceName[];
  /** What it is part of: the journal, the book of a chapter, the proceedings, the website. */
  containerTitle?: string;
  /** For a thesis, the university. */
  publisher?: string;
  publisherPlace?: string;
  /** Text, because it can be "2019–2020" or "in press". */
  year?: string;
  month?: number;
  day?: number;
  volume?: string;
  issue?: string;
  /** Where it stands in what it is part of; for a book, how many pages it has. */
  pages?: string;
  edition?: string;
  DOI?: string;
  ISBN?: string;
  URL?: string;
  accessed?: SourceDate;
  /** Of a report, a standard, a law, or an article that has a number and no pages. */
  number?: string;
  /** What kind of thesis, report or law it is: "PhD thesis". */
  genre?: string;
  /** A language tag: "en", "uk". */
  language?: string;
  /** Word's own id of the source. */
  guid?: string;
  /** What a Word file says of it that has no field here, as XML. */
  carried?: string[];
}

/** One source in a citation. A citation can have several. */
export interface CitationItem {
  tag: string;
  /** The pages, as typed: "12", "12-15", "chapter 3". */
  locator?: string;
  prefix?: string;
  suffix?: string;
  /** For "Smith (2020) shows": the text already names the author. */
  suppressAuthor?: boolean;
  suppressYear?: boolean;
  suppressTitle?: boolean;
  /** Word can say a volume on its own. */
  volume?: string;
}

export type CitationStyleId = "apa" | "mla" | "chicago" | "harvard" | "ieee" | "vancouver" | "dstu";

/** How a numbered style numbers: as the sources are cited, or by the alphabet. */
export type CitationOrder = "cited" | "alphabet";

export interface CitationStyleInfo {
  id: CitationStyleId;
  name: string;
  /** Sources are numbered, instead of named. */
  numbered: boolean;
}

export const CITATION_STYLES: readonly CitationStyleInfo[];

/** A stretch of formatted text. */
export interface RichSpan {
  text: string;
  italic?: boolean;
  link?: string;
}
export type RichText = RichSpan[];

export interface BibliographyEntry {
  tag: string;
  /** The number of a numbered style, as it is shown: "[1]". */
  label?: string;
  text: RichText;
}

/** Sources by their tag. */
export type Sources = Readonly<Record<string, Source>>;

export interface FormatOptions {
  style?: CitationStyleId;
  /** The document's language tag: numbered Ukrainian citations say "с.", English ones "p.". */
  language?: string;
  /** The sources that are cited, in the order they are first cited. Without it, all of them. */
  cited?: readonly string[];
  /** Also list the sources that nothing cites. */
  all?: boolean;
  /** How a numbered style numbers (default "cited"). "alphabet": Ukrainian sources first, then others
   *  in Cyrillic letters, then those in Latin ones. */
  order?: CitationOrder;
}

export interface CitationFormatter {
  citation(items: readonly CitationItem[]): RichText;
  bibliography(): BibliographyEntry[];
}

/** Formats the citations of one document. Numbers, year letters ("2020a") and initials depend on
 *  what else is cited, so give `cited` in the order of the text. */
export function createCitationFormatter(sources: Sources, options?: FormatOptions): CitationFormatter;
/** One citation: "(Smith, 2020, p. 5)". */
export function formatCitation(items: readonly CitationItem[], sources: Sources, options?: FormatOptions): RichText;
/** The list of sources, in the order of the style. */
export function formatBibliography(sources: Sources, options?: FormatOptions): BibliographyEntry[];
/** "References", "Works cited", "Список використаних джерел". */
export function bibliographyHeading(style: CitationStyleId, language?: string): string;
/** Formatted text without its formatting. */
export function plainText(text: RichText): string;

export interface ReadSources {
  sources: Source[];
  /** How many entries were left out: they had no title, author, editor, DOI or web address. */
  skipped: number;
}

/** Reads BibTeX, RIS or CSL-JSON, whichever it is. What can't be read is left out. */
export function parseSources(text: string): Source[];
/** The same, and how many entries were left out. */
export function readSources(text: string): ReadSources;
export function parseBibtex(text: string): Source[];
export function parseRis(text: string): Source[];
export function parseCslJson(text: string): Source[];
export function toBibtex(sources: Iterable<Source>): string;
export function toCslJson(sources: Iterable<Source>): Record<string, unknown>[];

/** A source from outside with only the fields that a source has, or null if there is nothing to
 *  it. */
export function cleanSource(value: unknown): Source | null;
/** A tag that isn't used yet: `wanted` if it will do, else like "Smith2020". */
export function makeTag(source: Source, used: { has(tag: string): boolean }, wanted?: string): string;
/** Whether two entries are one work: the same DOI, or the same title, year and first author. */
export function sameSource(a: Source, b: Source): boolean;
/** Groups of two or more that are one work. */
export function duplicateSources(sources: readonly Source[]): Source[][];
/** One source with what each of them knows; the first wins where they differ. */
export function mergeSources(group: readonly Source[]): Source;
/** Whether every word of `query` is found in it. */
export function matchesSource(source: Source, query: string): boolean;
