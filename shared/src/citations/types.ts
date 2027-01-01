// What a source is (a book, an article, a web page) and how a document cites it. The fields are
// close to CSL-JSON, so that libraries of references map onto them without loss.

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

export const SOURCE_TYPES: readonly SourceType[] = ["book", "chapter", "article", "conference", "thesis", "report", "webpage", "standard", "law", "other"];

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
  /** It came into the document with a citation, and nobody added it to the sources. Once no
   *  text cites it, it is as deleted as the citation (withoutLeftovers). */
  withCitation?: boolean;
  /** Tags it had before, and those of others that were merged into it. */
  formerTags?: string[];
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

export interface CitationSettings {
  style: CitationStyleId;
  /** Absent = as they are cited. Styles that name the author are by the alphabet anyway. */
  order?: CitationOrder;
  /** The pages in ДСТУ are "с. 12", although the text is marked as English: Word did that to text
   *  that said nothing of its language. Another style takes it away. */
  language?: "uk";
  /** What the Word file said, written back for as long as nobody picks another style. */
  word?: { selectedStyle: string; styleName?: string; version?: string };
}

export interface CitationStyleInfo {
  id: CitationStyleId;
  name: string;
  /** Sources are numbered, instead of named. */
  numbered: boolean;
}

export const CITATION_STYLES: readonly CitationStyleInfo[] = [
  { id: "apa", name: "APA (7th edition)", numbered: false },
  { id: "mla", name: "MLA (9th edition)", numbered: false },
  { id: "chicago", name: "Chicago, author-date (17th edition)", numbered: false },
  { id: "harvard", name: "Harvard (Cite Them Right)", numbered: false },
  { id: "ieee", name: "IEEE", numbered: true },
  { id: "vancouver", name: "Vancouver", numbered: true },
  { id: "dstu", name: "ДСТУ 8302:2015", numbered: true },
];

export const DEFAULT_CITATION_STYLE: CitationStyleId = "apa";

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
