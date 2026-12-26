import { describe, expect, it } from "vitest";
import { bibliographyHeading, createCitationFormatter, formatBibliography, formatCitation, type FormatOptions } from "./format";
import { plain } from "./text";
import { CITATION_STYLES, type CitationStyleId, type RichText, type Source, type SourceName } from "./types";

/** "Family, Given; Family, Given; =Organisation" */
const people = (text: string): SourceName[] =>
  text.split(";").map((p) => {
    const t = p.trim();
    if (t.startsWith("=")) return { literal: t.slice(1) };
    const [family, given, suffix] = t.split(",").map((x) => x.trim());
    return { family: family!, ...(given ? { given } : {}), ...(suffix ? { suffix } : {}) };
  });
const source = (type: Source["type"], fields: Partial<Omit<Source, "author" | "editor" | "translator">> & { author?: string; editor?: string; translator?: string }): Source => {
  const { author, editor, translator, ...rest } = fields;
  return { tag: "x", type, ...rest, ...(author ? { author: people(author) } : {}), ...(editor ? { editor: people(editor) } : {}), ...(translator ? { translator: people(translator) } : {}) };
};
/** Italics as *stars*. */
const marked = (t: RichText): string => t.map((s) => (s.italic ? `*${s.text}*` : s.text)).join("");
const entry = (style: CitationStyleId, s: Source, options: FormatOptions = {}): string => marked(formatBibliography({ [s.tag]: s }, { style, ...options })[0]!.text);
const sourcesOf = (...list: Source[]): Record<string, Source> => Object.fromEntries(list.map((s) => [s.tag, s]));
const book = (tag: string, author: string, year: string | undefined, title = `Book ${tag}`, more: Partial<Source> = {}): Source => ({ ...source("book", { author, title }), tag, ...(year ? { year } : {}), ...more });
const cite = (style: CitationStyleId, sources: Record<string, Source>, ...tags: (string | { tag: string; [k: string]: unknown })[]): string =>
  marked(formatCitation(tags.map((t) => (typeof t === "string" ? { tag: t } : t)), sources, { style }));

describe("APA 7", () => {
  it("writes an article", () => {
    expect(entry("apa", source("article", { author: "Grady, J. S.; Her, M.; Moreno, G.; Perez, C.; Yelinek, J.", year: "2019", title: "Emotions in storybooks: A comparison of storybooks that represent ethnic and racial groups in the United States", containerTitle: "Psychology of Popular Media Culture", volume: "8", issue: "3", pages: "207-217", DOI: "10.1037/ppm0000185" }))).toBe(
      "Grady, J. S., Her, M., Moreno, G., Perez, C., & Yelinek, J. (2019). Emotions in storybooks: A comparison of storybooks that represent ethnic and racial groups in the United States. *Psychology of Popular Media Culture*, *8*(3), 207–217. https://doi.org/10.1037/ppm0000185",
    );
  });
  it("writes an article that has a number and no pages", () => {
    expect(entry("apa", source("article", { author: "Burin, D.; Kilteni, K.", year: "2019", title: "Body ownership increases the interference", containerTitle: "PLOS ONE", volume: "14", issue: "1", number: "e0209899", DOI: "https://doi.org/10.1371/journal.pone.0209899" }))).toBe(
      "Burin, D., & Kilteni, K. (2019). Body ownership increases the interference. *PLOS ONE*, *14*(1), Article e0209899. https://doi.org/10.1371/journal.pone.0209899",
    );
  });
  it("names nineteen of more than twenty authors, and the last", () => {
    const many = Array.from({ length: 22 }, (_, i) => `Name${String.fromCharCode(65 + i)}, A.`).join("; ");
    const text = entry("apa", source("book", { author: many, year: "2020", title: "T" }));
    expect(text).toContain("NameS, A., . . . NameV, A. (2020).");
    expect(text).not.toContain("NameT");
    const twenty = Array.from({ length: 20 }, (_, i) => `Name${String.fromCharCode(65 + i)}, A.`).join("; ");
    expect(entry("apa", source("book", { author: twenty, year: "2020", title: "T" }))).toContain("NameS, A., & NameT, A. (2020).");
  });
  it("writes a book, its edition and its editors", () => {
    expect(entry("apa", source("book", { author: "Jackson, Lynne M.", year: "2019", title: "The psychology of prejudice: From attitudes to social action", edition: "2", publisher: "American Psychological Association", DOI: "10.1037/0000168-000" }))).toBe(
      "Jackson, L. M. (2019). *The psychology of prejudice: From attitudes to social action* (2nd ed.). American Psychological Association. https://doi.org/10.1037/0000168-000",
    );
    expect(entry("apa", source("book", { editor: "Hygum, E.; Pedersen, P. M.", year: "2010", title: "Early childhood education: Values and practices in Denmark", publisher: "Hans Reitzels Forlag", URL: "https://earlychildhoodeducation.digi.hansreitzel.dk/" }))).toBe(
      "Hygum, E., & Pedersen, P. M. (Eds.). (2010). *Early childhood education: Values and practices in Denmark*. Hans Reitzels Forlag. https://earlychildhoodeducation.digi.hansreitzel.dk/",
    );
  });
  it("writes a chapter of an edited book", () => {
    expect(entry("apa", source("chapter", { author: "Aron, L.; Botella, M.; Lubart, T.", year: "2019", title: "Culinary arts: Talent and their development", editor: "Subotnik, R. F.; Olszewski-Kubilius, P.; Worrell, F. C.", containerTitle: "The psychology of high performance: Developing human potential into domain-specific talent", pages: "345-359", publisher: "American Psychological Association", DOI: "10.1037/0000120-016" }))).toBe(
      "Aron, L., Botella, M., & Lubart, T. (2019). Culinary arts: Talent and their development. In R. F. Subotnik, P. Olszewski-Kubilius, & F. C. Worrell (Eds.), *The psychology of high performance: Developing human potential into domain-specific talent* (pp. 345–359). American Psychological Association. https://doi.org/10.1037/0000120-016",
    );
  });
  it("writes web pages, with a retrieval date only where there is no other", () => {
    expect(entry("apa", source("webpage", { author: "=National Institute of Mental Health", year: "2018", month: 7, title: "Anxiety disorders", containerTitle: "U.S. Department of Health and Human Services, National Institutes of Health", URL: "https://www.nimh.nih.gov/health/topics/anxiety-disorders/index.shtml", accessed: { year: "2020", month: 1, day: 9 } }))).toBe(
      "National Institute of Mental Health. (2018, July). *Anxiety disorders*. U.S. Department of Health and Human Services, National Institutes of Health. https://www.nimh.nih.gov/health/topics/anxiety-disorders/index.shtml",
    );
    expect(entry("apa", source("webpage", { author: "=U.S. Census Bureau", title: "U.S. and world population clock", containerTitle: "U.S. Department of Commerce", URL: "https://www.census.gov/popclock/", accessed: { year: "2020", month: 1, day: 9 } }))).toBe(
      "U.S. Census Bureau. (n.d.). *U.S. and world population clock*. U.S. Department of Commerce. Retrieved January 9, 2020, from https://www.census.gov/popclock/",
    );
  });
  it("doesn't repeat a site or a publisher that is the author", () => {
    expect(entry("apa", source("webpage", { author: "=World Health Organization", year: "2018", month: 5, day: 24, title: "The top 10 causes of death", containerTitle: "World Health Organization", URL: "https://www.who.int/x" }))).toBe(
      "World Health Organization. (2018, May 24). *The top 10 causes of death*. https://www.who.int/x",
    );
  });
  it("writes a thesis and a report", () => {
    expect(entry("apa", source("thesis", { author: "Miranda, C.", year: "2019", title: "Exploring the lived experiences of foster youth", publisher: "Pepperdine University" }))).toBe(
      "Miranda, C. (2019). *Exploring the lived experiences of foster youth* [Doctoral dissertation, Pepperdine University].",
    );
    expect(entry("apa", source("report", { author: "=National Cancer Institute", year: "2019", title: "Taking time: Support for people with cancer", number: "18-2059", publisher: "U.S. Department of Health and Human Services" }))).toBe(
      "National Cancer Institute. (2019). *Taking time: Support for people with cancer* (Report No. 18-2059). U.S. Department of Health and Human Services.",
    );
  });
  it("puts the title first when nobody is named", () => {
    expect(entry("apa", source("book", { year: "2019", title: "Merriam-Webster's dictionary", publisher: "Merriam-Webster" }))).toBe("*Merriam-Webster's dictionary*. (2019). Merriam-Webster.");
  });
  it("keeps a suffix, and hyphens in given names", () => {
    expect(entry("apa", source("book", { author: "King, Martin Luther, Jr.; Sartre, Jean-Paul", year: "1960", title: "T" }))).toBe("King, M. L., Jr., & Sartre, J.-P. (1960). *T*.");
  });

  const s = sourcesOf(
    book("luna", "Luna, D.", "2020"), book("salas", "Salas, E.; D'Agostino, L.", "2020"), book("martin", "Martin, A.; Bell, B.; Cole, C.", "2020"),
    book("none", "Poe, E.", undefined), book("smithA", "Smith, Ann", "2018"), book("smithB", "Smith, Bob", "2019"),
    { ...source("book", { title: "Interpersonal skills: A guide", year: "2019" }), tag: "untitled" }, { ...source("article", { title: "Understanding sensory memory", year: "2018" }), tag: "article" },
    { ...source("webpage", { author: "=World Health Organization", title: "Causes", year: "2018" }), tag: "who" },
  );
  it("cites one, two and more authors", () => {
    expect(cite("apa", s, "luna")).toBe("(Luna, 2020)");
    expect(cite("apa", s, "salas")).toBe("(Salas & D'Agostino, 2020)");
    expect(cite("apa", s, "martin")).toBe("(Martin et al., 2020)");
    expect(cite("apa", s, "who")).toBe("(World Health Organization, 2018)");
    expect(cite("apa", s, "none")).toBe("(Poe, n.d.)");
  });
  it("names what has no author by its title", () => {
    expect(cite("apa", s, "untitled")).toBe("(*Interpersonal Skills*, 2019)");
    expect(cite("apa", s, "article")).toBe("(“Understanding Sensory Memory”, 2018)");
  });
  it("takes pages, a prefix, a suffix and an author named in the sentence", () => {
    expect(cite("apa", s, { tag: "luna", locator: "12" })).toBe("(Luna, 2020, p. 12)");
    expect(cite("apa", s, { tag: "luna", locator: "12-15" })).toBe("(Luna, 2020, pp. 12–15)");
    expect(cite("apa", s, { tag: "luna", locator: "3, 7" })).toBe("(Luna, 2020, pp. 3, 7)");
    expect(cite("apa", s, { tag: "luna", locator: "Chapter 3" })).toBe("(Luna, 2020, Chapter 3)");
    expect(cite("apa", s, { tag: "luna", prefix: "see", suffix: "for a review" })).toBe("(see Luna, 2020, for a review)");
    expect(cite("apa", s, { tag: "luna", suppressAuthor: true, locator: "5" })).toBe("(2020, p. 5)");
    expect(cite("apa", s, { tag: "luna", suppressYear: true })).toBe("(Luna)");
  });
  it("puts several sources in the order of the list", () => {
    expect(cite("apa", s, "salas", "luna")).toBe("(Luna, 2020; Salas & D'Agostino, 2020)");
  });
  it("gives the initials of two people of one name", () => {
    expect(cite("apa", s, "smithA", "smithB")).toBe("(A. Smith, 2018; B. Smith, 2019)");
  });
  it("takes initials and a full given name for one person", () => {
    const one = sourcesOf(book("a", "Smith, John", "2018"), book("b", "Smith, J.", "2019"));
    expect(cite("apa", one, "a")).toBe("(Smith, 2018)");
  });
  it("tells works of one year apart by a letter, in the order of their titles", () => {
    const same = sourcesOf(book("z", "Judge, T.", "2012", "Zeal"), book("a", "Judge, T.", "2012", "The ardour"), book("old", "Judge, T.", "2009"), book("n1", "Judge, T.", undefined, "B"), book("n2", "Judge, T.", undefined, "A"));
    expect(cite("apa", same, "z")).toBe("(Judge, 2012b)");
    expect(cite("apa", same, "z", "a", "old")).toBe("(Judge, 2009, 2012a, 2012b)");
    expect(cite("apa", same, "n1")).toBe("(Judge, n.d.-b)");
    const list = formatBibliography(same, { style: "apa" }).map((e) => plain(e.text));
    expect(list).toEqual(["Judge, T. (n.d.-a). A.", "Judge, T. (n.d.-b). B.", "Judge, T. (2009). Book old.", "Judge, T. (2012a). The ardour.", "Judge, T. (2012b). Zeal."]);
  });
  it("names more authors when two works would be cited alike", () => {
    const alike = sourcesOf(book("a", "Kapoor, A.; Bloom, B.; Montez, C.; Warner, D.; Hill, E.", "2017"), book("b", "Kapoor, A.; Bloom, B.; Zucker, C.; Tang, D.; Daniels, E.", "2017"));
    expect(cite("apa", alike, "a")).toBe("(Kapoor, Bloom, Montez, et al., 2017)");
    expect(cite("apa", alike, "b")).toBe("(Kapoor, Bloom, Zucker, et al., 2017)");
  });
});

describe("Harvard (Cite Them Right)", () => {
  it("writes a book, a chapter and an article", () => {
    expect(entry("harvard", source("book", { author: "Grix, J.; Watkins, G.", year: "2010", title: "Information skills: finding and using the right resources", publisher: "Palgrave Macmillan" }))).toBe(
      "Grix, J. and Watkins, G. (2010) *Information skills: finding and using the right resources*. Palgrave Macmillan.",
    );
    expect(entry("harvard", source("chapter", { author: "Isenhour, C.", year: "2015", title: "Sustainable consumption and its discontents", editor: "Kopnina, H.; Shoreman-Ouimet, E.", containerTitle: "Sustainability: key issues", publisher: "Routledge", pages: "133-154" }))).toBe(
      "Isenhour, C. (2015) ‘Sustainable consumption and its discontents’, in H. Kopnina and E. Shoreman-Ouimet (eds.) *Sustainability: key issues*. Routledge, pp. 133–154.",
    );
    expect(entry("harvard", source("article", { author: "Borden, S.L.; Tew, C.", year: "2007", title: "The role of journalist and the performance of journalism", containerTitle: "Journal of Mass Media Ethics", volume: "22", issue: "4", pages: "300–314" }))).toBe(
      "Borden, S.L. and Tew, C. (2007) ‘The role of journalist and the performance of journalism’, *Journal of Mass Media Ethics*, 22(4), pp. 300–314.",
    );
  });
  it("writes what is on the web, with the day it was seen", () => {
    const accessed = { year: "2021", month: 8, day: 3 };
    expect(entry("harvard", source("webpage", { author: "Magee, A.", year: "2023", title: "How to keep your eyes healthy and protect your vision?", URL: "https://www.bupa.co.uk/x", accessed: { year: "2025", month: 3, day: 26 } }))).toBe(
      "Magee, A. (2023) *How to keep your eyes healthy and protect your vision?* Available at: https://www.bupa.co.uk/x (Accessed: 26 March 2025).",
    );
    expect(entry("harvard", source("webpage", { year: "2021", title: "The Salle des États", URL: "https://www.louvre.fr/x", accessed }))).toBe("*The Salle des États* (2021) Available at: https://www.louvre.fr/x (Accessed: 3 August 2021).");
    expect(entry("harvard", source("thesis", { author: "Robinson, F.J.G.", year: "1972", title: "Trends in education in Northern England", publisher: "Newcastle University", URL: "http://hdl.handle.net/10443/511", accessed }))).toBe(
      "Robinson, F.J.G. (1972) *Trends in education in Northern England*. PhD thesis. Newcastle University. Available at: http://hdl.handle.net/10443/511 (Accessed: 3 August 2021).",
    );
    expect(entry("harvard", source("article", { author: "Geddes, L.", year: "2021", month: 7, day: 16, title: "Long Covid has more than 200 symptoms", containerTitle: "The Guardian", URL: "https://www.theguardian.com/x", accessed }))).toBe(
      "Geddes, L. (2021) ‘Long Covid has more than 200 symptoms’, *The Guardian*, 16 July. Available at: https://www.theguardian.com/x (Accessed: 3 August 2021).",
    );
  });
  it("cites up to three authors by name, and works by year", () => {
    const s = sourcesOf(book("hill", "Hill, A.; Smith, B.; Jones, C.", "1997"), book("harrison", "Harrison, A.; B, B.; C, C.; D, D.", "2003"), book("jones", "Jones, A.; Henry, B.", "2011"), book("poe", "Poe, E.", undefined));
    expect(cite("harvard", s, "hill")).toBe("(Hill, Smith and Jones, 1997)");
    expect(cite("harvard", s, "harrison")).toBe("(Harrison *et al.*, 2003)");
    expect(cite("harvard", s, { tag: "jones", locator: "1150" })).toBe("(Jones and Henry, 2011, p. 1150)");
    expect(cite("harvard", s, "jones", "harrison", "hill")).toBe("(Hill, Smith and Jones, 1997; Harrison *et al.*, 2003; Jones and Henry, 2011)");
    expect(cite("harvard", s, "poe")).toBe("(Poe, no date)");
  });
  it("gives works of one author and year letters by title", () => {
    const s = sourcesOf(book("bye", "Smith, L.", "2001", "Bye bye yellow brick road"), book("another", "Smith, L.", "2001", "Another life to live for Dorothy"));
    expect(cite("harvard", s, { tag: "bye", locator: "20" })).toBe("(Smith, 2001b, p. 20)");
    expect(plain(formatBibliography(s, { style: "harvard" })[0]!.text)).toContain("Smith, L. (2001a) Another life");
  });
});

describe("APA 7, what is said after a title", () => {
  it("is the translator of a part, and the number of a thesis", () => {
    expect(entry("apa", source("chapter", { author: "Halm, M.", year: "2008", title: "On truth", translator: "Sale, J.", editor: "Krull, D. F.", containerTitle: "Basic writings", pages: "111-138", publisher: "Tern Press" }))).toBe("Halm, M. (2008). On truth (J. Sale, Trans.). In D. F. Krull (Ed.), *Basic writings* (pp. 111–138). Tern Press.");
    expect(entry("apa", source("thesis", { author: "Holm, M.", year: "2017", title: "Resistance", number: "10289", publisher: "University of Ruhe" }))).toBe("Holm, M. (2017). *Resistance* (Publication No. 10289) [Doctoral dissertation, University of Ruhe].");
  });
});

describe("a source with nothing but an address", () => {
  const link: Source = { tag: "link", type: "webpage", URL: "https://example.org/a" };
  it("is listed by it in every style", () => {
    expect(CITATION_STYLES.map((s) => entry(s.id, link))).toEqual([
      "(n.d.). https://example.org/a", "https://example.org/a.", "n.d. https://example.org/a.", "(no date) Available at: https://example.org/a",
      "[Online]. Available: https://example.org/a", "[Internet]. [date unknown]. Available from: https://example.org/a", "URL: https://example.org/a.",
    ]);
  });
});

describe("Chicago 17, author-date", () => {
  it("writes books", () => {
    expect(entry("chicago", source("book", { author: "Strayed, Cheryl", year: "2012", title: "Wild: From lost to found on the Pacific Crest Trail", publisherPlace: "New York", publisher: "Alfred A. Knopf" }))).toBe(
      "Strayed, Cheryl. 2012. *Wild: From Lost to Found on the Pacific Crest Trail*. New York: Alfred A. Knopf.",
    );
    expect(entry("chicago", source("book", { author: "Berkman, Alexander; Bauer, Henry; Nold, Carol", year: "2011", title: "Prison Blossoms: Anarchist Voices from the American Past", publisherPlace: "Cambridge", publisher: "Harvard University Press" }))).toBe(
      "Berkman, Alexander, Henry Bauer, and Carol Nold. 2011. *Prison Blossoms: Anarchist Voices from the American Past*. Cambridge: Harvard University Press.",
    );
    expect(entry("chicago", source("book", { author: "García Márquez, Gabriel", year: "1988", title: "Love in the Time of Cholera", translator: "Grossman, Edith", publisherPlace: "London", publisher: "Cape" }))).toBe(
      "García Márquez, Gabriel. 1988. *Love in the Time of Cholera*. Translated by Edith Grossman. London: Cape.",
    );
  });
  it("writes a chapter, an article and a page", () => {
    expect(entry("chicago", source("chapter", { author: "Wiese, Andrew", year: "2006", title: "The house I live in", editor: "Kruse, Kevin M.; Sugrue, Thomas J.", containerTitle: "The new suburban history", pages: "99-119", publisherPlace: "Chicago", publisher: "University of Chicago Press" }))).toBe(
      "Wiese, Andrew. 2006. “The House I Live In.” In *The New Suburban History*, edited by Kevin M. Kruse and Thomas J. Sugrue, 99–119. Chicago: University of Chicago Press.",
    );
    expect(entry("chicago", source("article", { author: "Liu, Jui-Ch’i", year: "2015", title: "Beholding the feminine sublime: Lee Miller’s war photography", containerTitle: "Signs", volume: "40", issue: "2", pages: "308-319", DOI: "10.1086/678242" }))).toBe(
      "Liu, Jui-Ch’i. 2015. “Beholding the Feminine Sublime: Lee Miller’s War Photography.” *Signs* 40 (2): 308–19. https://doi.org/10.1086/678242.",
    );
    expect(entry("chicago", source("webpage", { author: "=Alliance for Linguistic Diversity", title: "Carpathian Romani", containerTitle: "Endangered Languages", URL: "http://www.endangeredlanguages.com/lang/3263", accessed: { year: "2017", month: 9, day: 11 } }))).toBe(
      "Alliance for Linguistic Diversity. n.d. “Carpathian Romani.” Endangered Languages. Accessed September 11, 2017. http://www.endangeredlanguages.com/lang/3263.",
    );
  });
  it("writes an issue with its month, and a volume alone", () => {
    const article = (more: Partial<Source>): string => entry("chicago", { ...source("article", { author: "Quill, Nora", year: "2015", title: "Margins", containerTitle: "Folio", volume: "40", pages: "308-319" }), ...more });
    expect(article({ issue: "2", month: 5 })).toBe("Quill, Nora. 2015. “Margins.” *Folio* 40, no. 2 (May): 308–19.");
    expect(article({})).toBe("Quill, Nora. 2015. “Margins.” *Folio* 40:308–19.");
  });
  it("lists seven of more than ten authors", () => {
    const eleven = Array.from({ length: 11 }, (_, i) => `N${String.fromCharCode(65 + i)}, A`).join("; ");
    expect(entry("chicago", source("book", { author: eleven, year: "2020", title: "T" }))).toContain("A NG, et al. 2020.");
  });
  it("cites", () => {
    const s = sourcesOf(book("strayed", "Strayed, Cheryl", "2012"), book("gf", "Grazer, Brian; Fishman, Charles", "2015"), book("bbn", "Berkman, A.; Bauer, H.; Nold, C.", "2011"), book("four", "A, A.; B, B.; C, C.; D, D.", "2010"), book("nd", "Poe, E.", undefined));
    expect(cite("chicago", s, { tag: "strayed", locator: "87-88" })).toBe("(Strayed 2012, 87–88)");
    expect(cite("chicago", s, { tag: "gf", locator: "188" })).toBe("(Grazer and Fishman 2015, 188)");
    expect(cite("chicago", s, "bbn")).toBe("(Berkman, Bauer, and Nold 2011)");
    expect(cite("chicago", s, "four", "strayed")).toBe("(A et al. 2010; Strayed 2012)");
    expect(cite("chicago", s, "nd")).toBe("(Poe, n.d.)");
  });
});

describe("MLA 9", () => {
  it("writes books and their parts", () => {
    expect(entry("mla", source("book", { author: "Gleick, James", year: "1987", title: "Chaos: Making a new science", publisher: "Penguin" }))).toBe("Gleick, James. *Chaos: Making a New Science*. Penguin, 1987.");
    expect(entry("mla", source("book", { author: "Gillespie, Paula; Lerner, Neal", year: "2000", title: "The Allyn and Bacon guide to peer tutoring", edition: "2", publisher: "Allyn and Bacon" }))).toBe(
      "Gillespie, Paula, and Neal Lerner. *The Allyn and Bacon Guide to Peer Tutoring*. 2nd ed., Allyn and Bacon, 2000.",
    );
    expect(entry("mla", source("book", { author: "Wysocki, Anne Frances; Johnson-Eilola, Johndan; Selfe, Cynthia", year: "2004", title: "Writing new media", publisher: "Utah State UP" }))).toBe("Wysocki, Anne Frances, et al. *Writing New Media*. Utah State UP, 2004.");
    expect(entry("mla", source("chapter", { author: "Harris, Muriel", year: "2000", title: "Talk to me: Engaging reluctant writers", editor: "Rafoth, Ben", containerTitle: "A tutor's guide: Helping writers one to one", publisher: "Heinemann", pages: "24-34" }))).toBe(
      "Harris, Muriel. “Talk to Me: Engaging Reluctant Writers.” *A Tutor's Guide: Helping Writers One to One*, edited by Ben Rafoth, Heinemann, 2000, pp. 24–34.",
    );
  });
  it("writes an article and a page", () => {
    expect(entry("mla", source("article", { author: "Baron, Naomi S.", year: "2013", month: 1, title: "Redefining reading: The impact of digital communication media", containerTitle: "PMLA", volume: "128", issue: "1", pages: "193-200" }))).toBe(
      "Baron, Naomi S. “Redefining Reading: The Impact of Digital Communication Media.” *PMLA*, vol. 128, no. 1, Jan. 2013, pp. 193–200.",
    );
    expect(entry("mla", source("webpage", { title: "How to make vegetarian chili", containerTitle: "eHow", URL: "https://www.ehow.com/x", accessed: { year: "2019", month: 9, day: 6 } }))).toBe("“How to Make Vegetarian Chili.” *eHow*, https://www.ehow.com/x. Accessed 6 Sept. 2019.");
  });
  it("cites by page, and by title where the author isn't enough", () => {
    const s = sourcesOf(book("one", "Baron, Naomi S.", "2013"), book("two", "Smith, A.; Jones, B.", "2001"), book("three", "Lee, A.; B, B.; C, C.", "2001"), book("m1", "Morrison, Toni", "1987", "Beloved"), book("m2", "Morrison, Toni", "1992", "Jazz: a novel"), { ...source("webpage", { title: "Impact of global warming" }), tag: "w" });
    expect(cite("mla", s, { tag: "one", locator: "194" })).toBe("(Baron 194)");
    expect(cite("mla", s, { tag: "one", locator: "193-200" })).toBe("(Baron 193–200)");
    expect(cite("mla", s, { tag: "two", locator: "12" })).toBe("(Smith and Jones 12)");
    expect(cite("mla", s, "three")).toBe("(Lee et al.)");
    expect(cite("mla", s, { tag: "m2", locator: "3" })).toBe("(Morrison, *Jazz* 3)");
    expect(cite("mla", s, "w")).toBe("(“Impact of Global Warming”)");
    expect(cite("mla", s, { tag: "one", suppressAuthor: true, locator: "5" })).toBe("(5)");
    expect(cite("mla", s, { tag: "one", suppressAuthor: true, suppressTitle: true })).toBe("(*Book One*)");
    expect(cite("mla", s, { tag: "one", suppressAuthor: true })).toBe("(*Book One*)");
  });
});

describe("IEEE", () => {
  it("writes the kinds in its reference guide", () => {
    expect(entry("ieee", source("book", { author: "Hemmingsen, S. M.", year: "1997", title: "Soft science", publisherPlace: "Saskatoon, Canada", publisher: "University of Saskatchewan Press" }))).toBe("S. M. Hemmingsen, *Soft Science*. Saskatoon, Canada: University of Saskatchewan Press, 1997.");
    expect(entry("ieee", source("book", { editor: "Prufrock, J. A.", year: "2004", title: "Lasers", edition: "2nd", publisherPlace: "New York, NY", publisher: "McGraw-Hill" }))).toBe("J. A. Prufrock, Ed., *Lasers*, 2nd ed. New York, NY: McGraw-Hill, 2004.");
    expect(entry("ieee", source("chapter", { author: "Rezi, A.; Allam, M.", year: "1995", title: "Techniques in array processing by means of transformations", containerTitle: "Control and Dynamic Systems", volume: "69", editor: "Leondes, C. T.", publisherPlace: "San Diego, CA", publisher: "Academic Press", pages: "133-180" }))).toBe(
      "A. Rezi and M. Allam, “Techniques in array processing by means of transformations,” in *Control and Dynamic Systems*, vol. 69, C. T. Leondes, Ed. San Diego, CA: Academic Press, 1995, pp. 133–180.",
    );
    expect(entry("ieee", source("article", { author: "Beveridge, J. R.; Riseman, E. M.", year: "1997", month: 6, title: "How easy is matching 2D line models using local search?", containerTitle: "IEEE Transactions on Pattern Analysis and Machine Intelligence", volume: "19", issue: "2", pages: "564-579" }))).toBe(
      "J. R. Beveridge and E. M. Riseman, “How easy is matching 2D line models using local search?” *IEEE Transactions on Pattern Analysis and Machine Intelligence*, vol. 19, no. 2, pp. 564–579, Jun. 1997.",
    );
    expect(entry("ieee", source("conference", { author: "Osifchin, N.; Vau, G.", year: "1997", title: "Power considerations for the modernization of telecommunications", containerTitle: "Second International Telecommunications Energy Special Conference", pages: "9-16" }))).toBe(
      "N. Osifchin and G. Vau, “Power considerations for the modernization of telecommunications,” in *Second International Telecommunications Energy Special Conference*, 1997, pp. 9–16.",
    );
    expect(entry("ieee", source("thesis", { author: "Zhang, H.", year: "1997", title: "Delay-insensitive networks", genre: "M.S. thesis", publisher: "University of Illinois at Urbana-Champaign", publisherPlace: "Urbana, IL" }))).toBe(
      "H. Zhang, “Delay-insensitive networks,” M.S. thesis, University of Illinois at Urbana-Champaign, Urbana, IL, 1997.",
    );
    expect(entry("ieee", source("standard", { year: "1969", title: "IEEE Criteria for Class IE Electric Systems", number: "IEEE Standard 308" }))).toBe("*IEEE Criteria for Class IE Electric Systems*, IEEE Standard 308, 1969.");
  });
  it("shortens more than six authors", () => {
    const seven = Array.from({ length: 7 }, (_, i) => `N${i}, A.`).join("; ");
    expect(entry("ieee", source("book", { author: seven, year: "2020", title: "T" }))).toBe("A. N0 *et al.*, *T*, 2020.");
  });
  it("numbers by first appearance, whatever the order of the sources", () => {
    const s = sourcesOf(...["a", "b", "c", "d", "e"].map((t) => book(t, `${t.toUpperCase()}, X.`, "2020")));
    const f = createCitationFormatter(s, { style: "ieee", cited: ["c", "a", "e", "b"] });
    const at = (...tags: string[]): string => plain(f.citation(tags.map((tag) => ({ tag }))));
    expect(at("c")).toBe("[1]");
    expect(at("e", "c", "a")).toBe("[1]–[3]");
    expect(at("a", "c")).toBe("[1], [2]");
    expect(at("b", "c")).toBe("[1], [4]");
    expect(plain(f.citation([{ tag: "a", locator: "12" }, { tag: "c" }]))).toBe("[1], [2, p. 12]");
    expect(f.bibliography().map((e) => `${e.label} ${e.tag}`)).toEqual(["[1] c", "[2] a", "[3] e", "[4] b"]);
    expect(createCitationFormatter(s, { style: "ieee", cited: ["c"], all: true }).bibliography()).toHaveLength(5);
  });
});

describe("Vancouver", () => {
  it("writes the samples of the National Library of Medicine", () => {
    expect(entry("vancouver", source("article", { author: "Halpern, Scott D.; Ubel, Peter A.; Caplan, Arthur L.", year: "2002", month: 7, day: 25, title: "Solid-organ transplantation in HIV-infected patients", containerTitle: "N Engl J Med", volume: "347", issue: "4", pages: "284-287" }))).toBe(
      "Halpern SD, Ubel PA, Caplan AL. Solid-organ transplantation in HIV-infected patients. N Engl J Med. 2002 Jul 25;347(4):284-7.",
    );
    expect(entry("vancouver", source("book", { author: "Murray, PR; Rosenthal, KS; Kobayashi, GS; Pfaller, MA", year: "2002", title: "Medical microbiology", edition: "4th", publisherPlace: "St. Louis", publisher: "Mosby" }))).toBe("Murray PR, Rosenthal KS, Kobayashi GS, Pfaller MA. Medical microbiology. 4th ed. St. Louis: Mosby; 2002.");
    expect(entry("vancouver", source("chapter", { author: "Meltzer, PS; Kallioniemi, A; Trent, JM", year: "2002", title: "Chromosome alterations in human solid tumors", editor: "Vogelstein, B; Kinzler, KW", containerTitle: "The genetic basis of human cancer", publisherPlace: "New York", publisher: "McGraw-Hill", pages: "93-113" }))).toBe(
      "Meltzer PS, Kallioniemi A, Trent JM. Chromosome alterations in human solid tumors. In: Vogelstein B, Kinzler KW, editors. The genetic basis of human cancer. New York: McGraw-Hill; 2002. p. 93-113.",
    );
    expect(entry("vancouver", source("thesis", { author: "Borkowski, MM", year: "2002", title: "Infant sleep and feeding: a telephone survey of Hispanic Americans", publisherPlace: "Mount Pleasant (MI)", publisher: "Central Michigan University" }))).toBe(
      "Borkowski MM. Infant sleep and feeding: a telephone survey of Hispanic Americans [dissertation]. Mount Pleasant (MI): Central Michigan University; 2002.",
    );
  });
  it("names six authors and then the rest", () => {
    const seven = Array.from({ length: 7 }, (_, i) => `N${i}, A.`).join("; ");
    expect(entry("vancouver", source("book", { author: seven, year: "2020", title: "T" }))).toMatch(/^N0 A, .*N5 A, et al\. T\./);
  });
  it("cites in round brackets", () => {
    const s = sourcesOf(...["a", "b", "c", "d", "e"].map((t) => book(t, `${t}, X.`, "2020")));
    expect(cite("vancouver", s, "e", "a", "d", "c")).toBe("(1,3–5)");
    expect(cite("vancouver", s, { tag: "b", prefix: "see", suffix: "for more" }, { tag: "c", locator: "7" })).toBe("(see 2, for more; 3, p. 7)");
  });
});

describe("ДСТУ 8302:2015", () => {
  it("writes what the libraries' handouts show", () => {
    expect(entry("dstu", source("book", { author: "Денисенко, М. П.; Догмачов, В. М.; Кабанов, В. Г.", year: "2010", title: "Кредитування та ризики : навч. посіб.", publisherPlace: "Київ", pages: "213" }))).toBe(
      "Денисенко М. П., Догмачов В. М., Кабанов В. Г. Кредитування та ризики : навч. посіб. Київ, 2010. 213 с.",
    );
    expect(entry("dstu", source("book", { author: "Жидецький, Юрій Цезарович; Б, Б.; В, В.; Г, Г.", year: "2001", title: "Поліграфічні матеріали : підруч.", publisherPlace: "Львів", pages: "328" }))).toBe("Поліграфічні матеріали : підруч. / Ю. Ц. Жидецький та ін. Львів, 2001. 328 с.");
    expect(entry("dstu", source("thesis", { author: "Кузьмінов, Б. П.", year: "2006", title: "Хімічна небезпека у сучасному поліграфічному виробництві як гігієнічна проблема", genre: "дис. … д-ра мед. наук", number: "14.02.01", publisherPlace: "Львів", pages: "373" }))).toBe(
      "Кузьмінов Б. П. Хімічна небезпека у сучасному поліграфічному виробництві як гігієнічна проблема : дис. … д-ра мед. наук : 14.02.01. Львів, 2006. 373 с.",
    );
    expect(entry("dstu", source("article", { author: "Полтавська, Т.", year: "2002", title: "Філософія особистості у спадщині К. Г. Юнга", containerTitle: "Філософські пошуки", issue: "Вип. 13", pages: "219-225" }))).toBe(
      "Полтавська Т. Філософія особистості у спадщині К. Г. Юнга. *Філософські пошуки*. 2002. Вип. 13. С. 219–225.",
    );
    expect(entry("dstu", source("webpage", { year: "2008", title: "До відома аспірантів", containerTitle: "Львів. держ. ун-т фіз. культури", URL: "http://ldufk.edu.ua/index.php", accessed: { year: "2009", month: 5, day: 16 } }))).toBe(
      "До відома аспірантів. *Львів. держ. ун-т фіз. культури*. 2008. URL: http://ldufk.edu.ua/index.php (дата звернення: 16.05.2009).",
    );
  });
  it("writes a law, a standard, and an English source in English", () => {
    expect(entry("dstu", source("law", { title: "Про вищу освіту", genre: "Закон України", year: "2014", month: 7, day: 1, number: "1556-VII", URL: "https://zakon.rada.gov.ua/laws/show/1556-18" }))).toBe("Про вищу освіту : Закон України від 01.07.2014 р. № 1556-VII. URL: https://zakon.rada.gov.ua/laws/show/1556-18.");
    expect(entry("dstu", source("standard", { title: "Інформація та документація. Бібліографічне посилання", number: "ДСТУ 8302:2015", year: "2016", publisherPlace: "Київ", pages: "16" }))).toBe("ДСТУ 8302:2015. Інформація та документація. Бібліографічне посилання. Київ, 2016. 16 с.");
    expect(entry("dstu", source("article", { author: "Smith, John", year: "2020", title: "On sleep", containerTitle: "Sleep", volume: "5", issue: "3", pages: "1-9", DOI: "10.1000/1" }))).toBe("Smith J. On sleep. *Sleep*. 2020. Vol. 5, № 3. P. 1–9. DOI: https://doi.org/10.1000/1.");
  });
  it("leaves colons in titles alone, and gives a newspaper its day", () => {
    expect(entry("dstu", source("article", { author: "Гай, О.", year: "2015", month: 1, day: 27, title: "Хронограф: події", containerTitle: "Рідний край", pages: "8" }))).toBe("Гай О. Хронограф: події. *Рідний край*. 2015. 27 січня. С. 8.");
  });
  it("cites with Ukrainian page signs", () => {
    const s = sourcesOf(...["a", "b", "c", "d"].map((t) => book(t, `${t}, X.`, "2020")));
    expect(cite("dstu", s, { tag: "a", locator: "5" })).toBe("[1, с. 5]");
    expect(cite("dstu", s, { tag: "b", locator: "45-47" }, "d")).toBe("[2, с. 45–47; 4]");
    expect(cite("dstu", s, "a", "b", "c")).toBe("[1–3]");
  });
});

describe("the list", () => {
  it("shows only what is cited, unless asked for all", () => {
    const s = sourcesOf(book("b", "B, B.", "2020"), book("a", "A, A.", "2020"), book("c", "C, C.", "2020"));
    expect(formatBibliography(s, { cited: ["c", "a", "gone"] }).map((e) => e.tag)).toEqual(["a", "c"]);
    expect(formatBibliography(s, { cited: ["c"], all: true }).map((e) => e.tag)).toEqual(["a", "b", "c"]);
  });
  it("puts a letter only where both works are listed", () => {
    const s = sourcesOf(book("a", "Smith, L.", "2001", "A"), book("b", "Smith, L.", "2001", "B"));
    expect(plain(createCitationFormatter(s, { cited: ["b"] }).citation([{ tag: "b" }]))).toBe("(Smith, 2001)");
  });
  it("is headed as the style and the language have it", () => {
    expect(bibliographyHeading("apa")).toBe("References");
    expect(bibliographyHeading("mla", "en-GB")).toBe("Works Cited");
    expect(bibliographyHeading("apa", "uk-UA")).toBe("Список використаних джерел");
    expect(bibliographyHeading("dstu")).toBe("Список використаних джерел");
  });
  it("links addresses", () => {
    const text = formatBibliography(sourcesOf(book("a", "A, A.", "2020", "T", { DOI: "doi:10.1/x" })))[0]!.text;
    expect(text[text.length - 1]).toEqual({ text: "https://doi.org/10.1/x", link: "https://doi.org/10.1/x" });
  });
  it("makes no link of an address that isn't one of the web", () => {
    const text = formatBibliography(sourcesOf(book("a", "A, A.", "2020", "T", { URL: "javascript:alert(1)" })))[0]!.text;
    expect(text.some((s) => s.link)).toBe(false);
  });
});

describe("authors of whom a list names only the first", () => {
  it.each<[CitationStyleId, string, string]>([
    ["apa", "(Smith et al., 2020)", "Smith, A., et al. (2020)"],
    ["mla", "(Smith et al.)", "Smith, Ann, et al. "],
    ["chicago", "(Smith et al. 2020)", "Smith, Ann, et al. 2020."],
    ["harvard", "(Smith *et al.*, 2020)", "Smith, A., et al. (2020)"],
    ["ieee", "[1]", "A. Smith et al., "],
    ["vancouver", "(1)", "Smith A, et al. "],
    ["dstu", "[1]", "Sleep / A. Smith et al."],
  ])("are and others in %s", (style, cited, listed) => {
    const s = source("article", { author: "Smith, Ann; =others", title: "Sleep", year: "2020", containerTitle: "J" });
    expect(cite(style, { x: s }, "x")).toBe(cited);
    expect(entry(style, s).startsWith(listed)).toBe(true);
  });
});
