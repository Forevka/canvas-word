// How each style writes a source in the list at the end, after the examples that its guide or
// university libraries publish. One function a style. In the text it is ./format.

import { creators, familyFirst, familyFirstInFull, familyThenInitials, hasNames, inFull, initialsFirst, isOthers, isPart, list, medical, surname } from "./names";
import {
  addressOf, bareDoi, dayMonthYear, dotted, doiUrl, enDash, hasDate, italic, joined, linked, monthDayYear, monthName, plain, quoted, rich, sentences, shortRange,
  shortestRange, stop, titleCase, yearMonthDay,
} from "./text";
import type { CitationStyleId, RichText, Source, SourceName } from "./types";

export interface EntryContext {
  /** The letter that tells two works of the same year apart: "a". */
  yearLetter: string;
  /** Of the document. */
  language?: string;
}

const isUrlOnly = (s: Source): boolean => !s.DOI && !!s.URL;
const digits = (v: string | undefined): boolean => /^\s*\d/.test(v ?? "");

/** "2" → "2nd ed."; the first edition isn't mentioned. */
function edition(value: string | undefined, word: string): string {
  const v = value?.trim();
  if (!v || /^1(st)?\b/i.test(v) || /^first\b/i.test(v)) return "";
  if (new RegExp(`\\b(ed|edn|edition)\\b`, "i").test(v)) return v;
  const n = /^(\d+)(?:st|nd|rd|th)?$/i.exec(v)?.[1];
  if (!n) return `${v} ${word}`;
  const tens = Number(n) % 100;
  const end = tens > 10 && tens < 14 ? "th" : (["th", "st", "nd", "rd"][Number(n) % 10] ?? "th");
  return `${n}${end} ${word}`;
}

const labelled = (label: string, value: string | undefined): string => (!value ? "" : /^\p{L}{2,}/u.test(value) ? value : `${label}${value}`);
const pagesLabel = (pages: string | undefined, one: string, many: string, range: (p: string) => string = enDash): string =>
  !pages ? "" : /\d\s*(-|–|—|,)\s*\w/.test(pages) ? `${many}${range(pages)}` : /^\w+$/.test(pages.trim()) && /\d/.test(pages) ? `${one}${pages.trim()}` : pages;
const sameAs = (s: Source, text: string | undefined): boolean => !!text && creators(s).names.some((n) => surname(n).toLowerCase() === text.toLowerCase());
const yearOr = (s: Source, none: string, letter: string): string => (s.year ? `${s.year}${letter}` : `${none}${letter ? `-${letter}` : ""}`);

// ---- APA 7 ----

function apaNames(names: readonly SourceName[]): string {
  const all = names.map((n) => familyFirst(n));
  if (isOthers(names[names.length - 1]) && all.length <= 20) return list(all, "&", "always");
  return all.length > 20 ? `${all.slice(0, 19).join(", ")}, . . . ${all[all.length - 1]!}` : list(all, "&", "always");
}

function apa(s: Source, c: EntryContext): RichText {
  const { names, editors } = creators(s);
  const day = s.type === "webpage" || (s.type === "article" && !s.volume) || s.type === "other" ? monthName(s.month) + (s.month && s.day ? ` ${s.day}` : "") : "";
  const date = `(${yearOr(s, "n.d.", c.yearLetter)}${s.year && day ? `, ${day}` : ""}).`;
  const part = isPart(s);
  const by = names.length ? (editors ? `${apaNames(names)} (${names.length > 1 ? "Eds" : "Ed"}.).` : stop(apaNames(names))) : "";

  const notes = joined(
    "; ",
    !editors && !part && hasNames(s.editor) ? `${list(s.editor.map((n) => initialsFirst(n)), "&", "three")}, ${s.editor.length > 1 ? "Eds" : "Ed"}.` : "",
    hasNames(s.translator) ? `${list(s.translator.map((n) => initialsFirst(n)), "&", "three")}, Trans.` : "",
  );
  const inBrackets = (...p: Parameters<typeof joined>[1][]): RichText => {
    const t = joined(", ", ...p);
    return t.length ? rich("(", t, ")") : [];
  };
  let title: RichText;
  if (part) title = joined(" ", s.title, notes.length ? rich("(", notes, ")") : "");
  else {
    const more =
      s.type === "report" ? inBrackets(labelled("Report No. ", s.number), edition(s.edition, "ed."))
      : s.type === "standard" || s.type === "law" ? inBrackets(s.number)
      : s.type === "thesis" ? inBrackets(labelled("Publication No. ", s.number))
      : inBrackets(edition(s.edition, "ed."), s.type === "book" || s.type === "other" ? labelled("Vol. ", s.volume) : "");
    title = joined(" ", italic(s.title), notes.length ? rich("(", notes, ")") : "", more, s.type === "thesis" ? `[${joinPlain(", ", s.genre ?? "Doctoral dissertation", s.publisher)}]` : "");
  }
  const lead = names.length ? rich(by, " ", date, " ", stop(title)) : joined(" ", stop(title), date);

  let source: RichText = [];
  if (s.type === "article" || (part && s.type === "conference" && s.volume && !s.publisher)) {
    source = stop(
      joined(", ", italic(s.containerTitle), s.volume || s.issue ? rich(italic(s.volume), s.issue ? `(${s.issue})` : "") : "", s.pages ? enDash(s.pages) : s.number ? `Article ${s.number}` : ""),
    );
  } else if (part) {
    const eds = hasNames(s.editor) ? `${list(s.editor.map((n) => initialsFirst(n)), "&", "three")} (${s.editor.length > 1 ? "Eds" : "Ed"}.), ` : "";
    source = s.containerTitle
      ? sentences(rich("In ", eds, joined(" ", italic(s.containerTitle), inBrackets(edition(s.edition, "ed."), labelled("Vol. ", s.volume), pagesLabel(s.pages, "p. ", "pp. ")))), s.publisher)
      : stop(s.publisher);
  } else if (s.type === "webpage") source = sameAs(s, s.containerTitle) ? [] : stop(s.containerTitle ?? s.publisher);
  else if (s.type !== "thesis" && !sameAs(s, s.publisher)) source = stop(s.publisher ?? s.containerTitle);

  const at = addressOf(s);
  const seen = isUrlOnly(s) && !s.year && hasDate(s.accessed) ? `Retrieved ${monthDayYear(s.accessed)}, from ` : "";
  return joined(" ", lead, source, at && rich(seen, at));
}

const joinPlain = (sep: string, ...parts: (string | undefined)[]): string => parts.filter(Boolean).join(sep);

// ---- MLA 9 ----

function mla(s: Source, c: EntryContext): RichText {
  const cased = (t: string | undefined): string => (t ? titleCase(t, s.language, c.language) : "");
  const { names, editors } = creators(s);
  const who = names.length > 2 || isOthers(names[1]) ? `${familyFirstInFull(names[0]!)}, et al.` : names.length === 2 ? `${familyFirstInFull(names[0]!)}, and ${inFull(names[1]!)}` : names.length ? familyFirstInFull(names[0]!) : "";
  const by = who ? stop(editors ? `${who}, ${names.length > 1 ? "editors" : "editor"}` : who) : [];
  const contained = isPart(s) || s.type === "webpage" || (s.type === "other" && !!s.containerTitle);
  const title = contained ? (s.title ? quoted(cased(s.title), ".") : "") : stop(italic(cased(s.title)));
  const people = (label: string, p: SourceName[] | undefined): string => (hasNames(p) ? `${label} ${p.length > 2 ? `${inFull(p[0]!)} et al.` : list(p.map(inFull), "and", "never")}` : "");
  const date = s.type === "article" || s.type === "webpage" ? dayMonthYear(s, "mla") : (s.year ?? "");
  const at = addressOf(s);
  const seen = isUrlOnly(s) && !s.year && hasDate(s.accessed) ? `Accessed ${dayMonthYear(s.accessed, "mla")}.` : "";
  if (s.type === "thesis") {
    return joined(" ", by, title, stop(s.year), stop(joinPlain(", ", s.publisher, s.genre ?? "PhD dissertation")), at && rich(at, "."), seen);
  }
  const rest = joined(
    ", ",
    contained ? italic(cased(s.containerTitle)) : "",
    editors ? "" : people("edited by", s.editor),
    people("translated by", s.translator),
    edition(s.edition, "ed."),
    s.type === "report" || s.type === "standard" || s.type === "law" ? s.number : "",
    labelled("vol. ", s.volume),
    labelled("no. ", s.issue),
    s.type === "article" || sameAs(s, s.publisher) || s.publisher === s.containerTitle ? "" : s.publisher,
    date,
    contained ? pagesLabel(s.pages, "p. ", "pp. ", (p) => shortRange(p, "mla")) : "",
    at,
  );
  const first = plain(rest)[0];
  if (first && rest[0] && !rest[0].italic && !rest[0].link) rest[0] = { ...rest[0], text: first.toUpperCase() + rest[0].text.slice(1) };
  return joined(" ", by, title, stop(rest), seen);
}

// ---- Chicago 17, author-date ----

function chicago(s: Source, c: EntryContext): RichText {
  const cased = (t: string | undefined): string => (t ? titleCase(t, s.language, c.language) : "");
  const { names, editors } = creators(s);
  const some = names.length > 10 ? names.slice(0, 7) : names;
  const written = some.map((n, i) => (i === 0 ? familyFirstInFull(n) : inFull(n)));
  const who = names.length > 10 ? `${written.join(", ")}, et al.` : list(written, "and", "always");
  const by = names.length ? stop(editors ? `${who}, ${names.length > 1 ? "eds" : "ed"}.` : who) : [];
  const year = `${yearOr(s, "n.d.", c.yearLetter)}${s.year ? "." : c.yearLetter ? "." : ""}`;
  const contained = isPart(s) || s.type === "webpage" || s.type === "thesis" || (s.type === "other" && !!s.containerTitle);
  const title = contained ? (s.title ? quoted(cased(s.title), ".") : "") : stop(italic(cased(s.title)));
  const lead = names.length ? joined(" ", by, year, title) : joined(" ", title, year);
  const people = (label: string, p: SourceName[] | undefined): string => (hasNames(p) ? `${label} ${list(p.map(inFull), "and", "three")}` : "");
  const pages = s.pages ? shortRange(s.pages, "chicago") : "";
  const imprint = joinPlain(": ", s.publisherPlace, sameAs(s, s.publisher) && s.type !== "book" ? undefined : s.publisher);

  let source: RichText;
  if (s.type === "article") {
    const when = s.month ? ` (${monthName(s.month)})` : "";
    const volume = s.volume && s.issue ? (when ? `${s.volume}, no. ${s.issue}${when}` : `${s.volume} (${s.issue})`) : s.issue ? `no. ${s.issue}${when}` : (s.volume ?? "");
    const on = !s.volume && !s.issue ? monthDayYear({ ...s, year: s.month ? s.year! : "" }) : "";
    source = stop(rich(italic(cased(s.containerTitle)), volume ? " " : "", volume, on ? `, ${on}` : "", pages || s.number ? `${!volume ? ", " : s.issue ? ": " : ":"}${pages || s.number}` : ""));
  } else if (isPart(s)) {
    source = sentences(
      s.containerTitle ? joined(", ", rich("In ", italic(cased(s.containerTitle))), edition(s.edition, "ed."), labelled("vol. ", s.volume), people("edited by", s.editor), pages) : "",
      people("Translated by", s.translator),
      imprint,
    );
  } else if (s.type === "thesis") source = stop(joinPlain(", ", s.genre ?? "PhD diss.", s.publisher));
  else if (s.type === "webpage") source = sentences(sameAs(s, s.containerTitle) ? "" : (s.containerTitle ?? s.publisher), s.month ? monthDayYear(s) : "");
  else {
    source = sentences(
      edition(s.edition, "ed."),
      labelled("Vol. ", s.volume),
      people("Translated by", s.translator),
      editors ? "" : people("Edited by", s.editor),
      s.type === "book" ? "" : s.number,
      s.containerTitle,
      imprint,
    );
  }
  const seen = isUrlOnly(s) && !s.year && hasDate(s.accessed) ? `Accessed ${monthDayYear(s.accessed)}.` : "";
  const at = addressOf(s);
  return joined(" ", lead, source, seen, at && rich(at, "."));
}

// ---- Harvard (Cite Them Right) ----

function harvard(s: Source, c: EntryContext): RichText {
  const { names, editors } = creators(s);
  const tight = names.map((n) => familyFirst(n, true));
  const who: RichText = names.length > 10 ? rich(tight[0], " ", italic("et al.")) : rich(list(tight, "and", "never"));
  const year = `(${s.year ? `${s.year}${c.yearLetter}` : `no date${c.yearLetter ? ` ${c.yearLetter}` : ""}`})`;
  const contained = isPart(s);
  const title = contained ? (s.title ? `‘${s.title}’` : "") : italic(s.title);
  const lead = names.length ? joined(" ", who, editors ? (names.length > 1 ? "(eds.)" : "(ed.)") : "", year, title) : joined(" ", title, year);
  const pages = pagesLabel(s.pages, "p. ", "pp. ");
  const at = addressOf(s);
  const available = at && rich("Available at: ", at, isUrlOnly(s) && hasDate(s.accessed) ? ` (Accessed: ${dayMonthYear(s.accessed)}).` : isUrlOnly(s) ? "" : ".");
  const eds = hasNames(s.editor) ? `${list(s.editor.map((n) => initialsFirst(n, true)), "and", "never")} (${s.editor.length > 1 ? "eds" : "ed"}.) ` : "";
  const translated = hasNames(s.translator) ? `Translated by ${list(s.translator.map((n) => initialsFirst(n, true)), "and", "never")}` : "";

  if (s.type === "article") {
    const volume = `${s.volume ?? ""}${s.issue ? `(${s.issue})` : ""}`;
    const on = !volume ? joinPlain(" ", s.month ? String(s.day ?? "") : "", monthName(s.month)) : "";
    return joined(" ", stop(joined(", ", lead, italic(s.containerTitle), volume, on, pages || labelled("article ", s.number))), available);
  }
  if (contained) return joined(" ", sentences(joined(", ", lead, s.containerTitle ? rich("in ", eds, italic(s.containerTitle)) : ""), edition(s.edition, "edn"), labelled("Vol. ", s.volume), joinPlain(", ", s.publisher, pages)), available);
  const details = sentences(
    s.type === "thesis" ? (s.genre ?? "PhD thesis") : "",
    edition(s.edition, "edn"),
    labelled("Vol. ", s.volume),
    translated,
    !editors && hasNames(s.editor) ? `Edited by ${list(s.editor.map((n) => initialsFirst(n, true)), "and", "never")}` : "",
    s.type === "report" || s.type === "standard" || s.type === "law" ? s.number : "",
    s.type === "webpage" && !sameAs(s, s.containerTitle) ? s.containerTitle : "",
    sameAs(s, s.publisher) ? "" : s.publisher,
  );
  // With no author the year follows the title, and nothing stands between it and what is next.
  return joined(" ", names.length ? stop(lead) : details.length ? stop(lead) : lead, details, available);
}

// ---- IEEE ----

function ieee(s: Source, c: EntryContext): RichText {
  const cased = (t: string | undefined): string => (t ? titleCase(t, s.language, c.language) : "");
  const { names, editors } = creators(s);
  const some = names.map((n) => initialsFirst(n));
  const who: RichText = names.length > 6 ? rich(some[0], " ", italic("et al.")) : rich(list(some, "and", "three"));
  const eds = (p: SourceName[] | undefined): string => (hasNames(p) ? `${list(p.map((n) => initialsFirst(n)), "and", "three")}, ${p.length > 1 ? "Eds." : "Ed."}` : "");
  const by = editors ? rich(who, names.length > 1 ? ", Eds." : ", Ed.") : who;
  const pages = pagesLabel(s.pages, "p. ", "pp. ");
  const date = joinPlain(" ", monthName(s.month, "ieee"), s.year);
  const doi = s.DOI ? rich("doi: ", linked(doiUrl(s.DOI), bareDoi(s.DOI))) : "";
  const online = isUrlOnly(s) ? rich(hasDate(s.accessed) ? `Accessed: ${monthDayYear(s.accessed, "ieee")}. ` : "", "[Online]. Available: ", linked(s.URL!.trim())) : "";
  const imprint = joinPlain(": ", s.publisherPlace, sameAs(s, s.publisher) ? undefined : s.publisher);
  const title = s.title ? quoted(s.title, ",") : "";
  /** The title in its quotation marks brings the comma with it. */
  const after = (rest: RichText): RichText => joined(" ", by.length ? rich(by, ",") : "", title, rest);

  if (s.type === "webpage") return joined(" ", by.length ? stop(by) : "", s.title ? quoted(s.title, ".") : "", stop(sameAs(s, s.containerTitle) ? "" : (s.containerTitle ?? s.publisher)), date ? `${date}.` : "", online);
  if (s.type === "article") {
    return joined(" ", stop(after(joined(", ", italic(cased(s.containerTitle)), labelled("vol. ", s.volume), labelled("no. ", s.issue), pages, !pages && s.number ? `Art. no. ${s.number}` : "", date, doi))), online);
  }
  if (s.type === "conference") {
    const where = s.containerTitle ? rich("in ", italic(cased(s.containerTitle))) : "";
    return joined(" ", stop(after(joined(", ", where, eds(s.editor), labelled("vol. ", s.volume), s.publisherPlace, s.publisher, date, pages, doi))), online);
  }
  if (s.type === "chapter") {
    const book = after(joined(", ", rich("in ", italic(cased(s.containerTitle))), labelled("vol. ", s.volume), eds(s.editor), edition(s.edition, "ed.")));
    return joined(" ", stop(joined(imprint ? " " : ", ", imprint ? stop(book) : book, joined(", ", imprint, s.year, pages, doi))), online);
  }
  if (s.type === "thesis") return joined(" ", stop(after(joined(", ", s.genre ?? "Ph.D. dissertation", s.publisher, s.publisherPlace, s.year, doi))), online);
  if (s.type === "report") return joined(" ", stop(after(joined(", ", sameAs(s, s.publisher) ? "" : s.publisher, s.publisherPlace, labelled("Rep. ", s.number), date, doi))), online);
  const book = joined(", ", by, italic(cased(s.title)), edition(s.edition, "ed."), labelled("vol. ", s.volume), !editors ? eds(s.editor) : "", s.type === "book" ? "" : s.number);
  return joined(" ", stop(joined(imprint ? " " : ", ", imprint ? stop(book) : book, joined(", ", imprint, s.type === "book" ? s.year : date, doi))), online);
}

// ---- Vancouver (NLM) ----

function vancouver(s: Source): RichText {
  const { names, editors } = creators(s);
  const people = (p: readonly SourceName[]): string => (p.length > 6 ? [...p.slice(0, 6).map(medical), "et al"] : p.map((n) => (isOthers(n) ? "et al" : medical(n)))).join(", ");
  const by = names.length ? stop(`${people(names)}${editors ? `, editor${names.length > 1 ? "s" : ""}` : ""}`) : "";
  const online = isUrlOnly(s);
  const cited = online && hasDate(s.accessed) ? ` [cited ${yearMonthDay(s.accessed)}]` : "";
  const doi = s.DOI ? rich("doi: ", linked(doiUrl(s.DOI), bareDoi(s.DOI))) : "";
  const available = online ? rich("Available from: ", linked(s.URL!.trim())) : "";
  const year = s.year ?? (s.type === "webpage" ? "[date unknown]" : "");
  const pages = s.pages ? shortestRange(s.pages) : "";
  const medium = online ? " [Internet]" : "";

  if (s.type === "article") {
    const place = `${s.volume ?? ""}${s.issue ? `(${s.issue})` : ""}`;
    const when = `${yearMonthDay(s)}${cited}`;
    const where = `${place ? `${when ? ";" : ""}${place}` : ""}${pages || s.number ? `:${pages || s.number}` : ""}`;
    return joined(" ", by, stop(s.title), stop(s.containerTitle ? `${s.containerTitle}${medium}` : medium.trim()), stop(`${when}${where}`), stop(doi), available);
  }
  const imprint = joinPlain("; ", joinPlain(": ", s.publisherPlace, s.publisher), `${s.type === "webpage" ? yearMonthDay({ ...s, year }) : year}${cited}`.trim());
  const eds = hasNames(s.editor) ? `${people(s.editor)}, editor${s.editor.length > 1 ? "s" : ""}. ` : "";
  if (isPart(s)) {
    return joined(
      " ", by, stop(s.title), s.containerTitle ? stop(`In: ${eds}${s.containerTitle}${medium}`) : "", stop(edition(s.edition, "ed.")), stop(labelled("Vol. ", s.volume)), stop(imprint),
      pages ? stop(labelled("p. ", pages)) : "", stop(doi), available,
    );
  }
  const kind = s.type === "thesis" ? ` [${s.genre ?? "dissertation"}]` : "";
  const site = s.type === "webpage" && s.containerTitle && !sameAs(s, s.containerTitle) ? s.containerTitle : "";
  return joined(
    " ", by, stop(`${s.title ?? ""}${kind}${medium}`.trim()), stop(site), stop(edition(s.edition, "ed.")), !editors && eds ? eds.trim() : "", stop(imprint),
    s.number && s.type !== "book" ? stop(s.type === "report" ? labelled("Report No.: ", s.number) : s.number) : "", stop(doi), available,
  );
}

// ---- ДСТУ 8302:2015 ----

interface DstuWords {
  others: string;
  volume: string;
  issue: string;
  page: string;
  /** After how many pages a book has. */
  pages: string;
  editor: string;
  editors: string;
  translator: string;
  thesis: string;
  edition(n: string): string;
  from: string;
  /** As they stand after a day. */
  months: string[];
}
const DSTU: Record<"uk" | "ru" | "en", DstuWords> = {
  uk: { others: "та ін.", volume: "Т. ", issue: "№ ", page: "С. ", pages: "с.", editor: "ред. ", editors: "ред.: ", translator: "пер. ", thesis: "дис.", edition: (n) => `${n}-${n === "2" ? "ге" : n === "3" ? "тє" : "те"} вид.`, from: "від", months: "січня лютого березня квітня травня червня липня серпня вересня жовтня листопада грудня".split(" ") },
  ru: { others: "и др.", volume: "Т. ", issue: "№ ", page: "С. ", pages: "с.", editor: "ред. ", editors: "ред.: ", translator: "пер. ", thesis: "дис.", edition: (n) => `${n}-е изд.`, from: "от", months: "января февраля марта апреля мая июня июля августа сентября октября ноября декабря".split(" ") },
  en: { others: "et al.", volume: "Vol. ", issue: "№ ", page: "P. ", pages: "p.", editor: "ed. by ", editors: "ed. by ", translator: "transl. by ", thesis: "PhD thesis", edition: (n) => edition(n, "ed."), from: "dated", months: Array.from({ length: 12 }, (_, i) => monthName(i + 1)) },
};

/** The standard writes a source in the source's own language. */
export const dstuLanguage = (s: Source): "uk" | "ru" | "en" => {
  const of = s.language?.slice(0, 2).toLowerCase();
  if (of === "uk" || of === "ru") return of;
  const text = `${s.title ?? ""} ${s.containerTitle ?? ""}`;
  return /[ыэъё]/i.test(text) ? "ru" : /[а-яіїєґ]/i.test(text) ? "uk" : "en";
};

const dstuNames = (s: Source): SourceName[] => creators({ ...s, editor: [] }).names;
/** Who an entry begins with. Up to three authors stand in front; of more, the first is named after
 *  the title. A standard and a law begin with their name. */
export const dstuFront = (s: Source): SourceName[] => {
  const names = dstuNames(s);
  return names.length < 4 && !isOthers(names[names.length - 1]) && s.type !== "standard" && s.type !== "law" ? names : [];
};
/** What an entry begins with where nobody stands in front. */
export const dstuHeading = (s: Source): string => joinPlain(" ", s.type === "standard" && s.number && !s.title?.includes(s.number) ? `${s.number}.` : "", s.title);

function dstu(s: Source): RichText {
  const w = DSTU[dstuLanguage(s)];
  const names = dstuNames(s);
  const front = dstuFront(s).length > 0;
  const by = front ? names.map(familyThenInitials).join(", ") : "";
  const people = (p: readonly SourceName[]): string => (p.length > 3 || isOthers(p[p.length - 1]) ? `${initialsFirst(p[0]!)} ${w.others}` : p.map((n) => initialsFirst(n)).join(", "));
  const eds = hasNames(s.editor) ? `${s.editor.length > 1 ? w.editors : w.editor}${people(s.editor)}` : "";
  const trans = hasNames(s.translator) ? `${w.translator}${people(s.translator)}` : "";
  const behind = (...p: (string | undefined)[]): string => {
    const t = joinPlain(" ; ", ...p);
    return t ? ` / ${t}` : "";
  };
  const byline = !front && names.length ? people(names) : "";
  const whose = joinPlain(" : ", s.publisherPlace, s.publisher);
  const out = joinPlain(", ", whose, s.year);
  const ed = /^\d+$/.test(s.edition ?? "") && s.edition !== "1" ? w.edition(s.edition!) : /^1(st)?$/.test(s.edition ?? "") ? "" : (s.edition ?? "");
  const pages = s.pages ? labelled(w.page, enDash(s.pages)) : "";
  const volume = joinPlain(", ", labelled(w.volume, s.volume), labelled(w.issue, s.issue));
  const at = s.DOI ? rich("DOI: ", linked(doiUrl(s.DOI)), ".") : s.URL ? rich("URL: ", linked(s.URL.trim()), hasDate(s.accessed) ? ` (дата звернення: ${dotted(s.accessed)}).` : ".") : "";
  const start = (title: RichText): RichText => (by ? rich(by, " ", title) : title);

  // A newspaper has a day where a journal has a volume.
  const on = !volume && s.month && s.day ? `${s.day} ${w.months[s.month - 1]!}` : "";
  if (s.type === "article") return joined(" ", stop(start(rich(s.title, behind(byline)))), stop(italic(s.containerTitle)), stop(s.year), stop(volume || on), stop(pages || labelled(w.issue, s.number)), at);
  if (isPart(s)) return joined(" ", stop(start(rich(s.title, behind(byline)))), stop(rich(italic(s.containerTitle), behind(eds, trans))), stop(ed), stop(out), stop(volume), stop(pages), at);
  if (s.type === "webpage") {
    const site = sameAs(s, s.containerTitle) ? "" : (s.containerTitle ?? "");
    return joined(" ", stop(start(rich(s.title, behind(byline)))), stop(italic(site)), stop(s.month ? dotted(s) : s.year), at);
  }
  const count = s.pages ? (digits(s.pages) && /^\s*\d+\s*$/.test(s.pages) ? `${s.pages.trim()} ${w.pages}` : s.pages) : "";
  if (s.type === "thesis") return joined(" ", stop(start(rich(joinPlain(" : ", s.title, s.genre ?? w.thesis, s.number), behind(byline)))), stop(out), stop(count), at);
  if (s.type === "standard") return joined(" ", stop(rich(dstuHeading(s))), stop(out), stop(count), at);
  if (s.type === "law") {
    const act = joinPlain(" ", s.genre, s.month ? `${w.from} ${dotted(s)}${w.from === "від" ? " р." : ""}` : "", s.number ? `№ ${s.number.replace(/^№\s*/, "")}` : "");
    return joined(" ", stop(joinPlain(" : ", s.title, act)), stop(italic(s.containerTitle)), stop(s.month ? whose : out), stop(labelled(w.issue, s.issue)), stop(pages), at);
  }
  return joined(" ", stop(start(rich(joinPlain(" : ", s.title, s.type === "report" ? joinPlain(" ", s.genre, s.number) : ""), behind(byline, eds, trans)))), stop(ed), stop(labelled(w.volume, s.volume)), stop(out), stop(count), at);
}

export const ENTRY: Record<CitationStyleId, (s: Source, c: EntryContext) => RichText> = { apa, mla, chicago, harvard, ieee, vancouver, dstu };
