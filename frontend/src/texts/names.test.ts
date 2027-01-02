// What an opened file says and has: the notes of the importer, the names of objects and of styles. Nobody who reads Ukrainian gets an English sentence.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import ts from "typescript";
import { ImportError } from "../import/docx/types";
import { acceptedWarning, allAcceptedWarning, type AcceptedPlace } from "../review/ooxml/accepted";
import { warningText, whyNotOpened } from "../ui/fileNotes";
import { fileNotes } from "./en/fileNotes";
import { loadLanguage } from "./language";
import { shared } from "./en/shared";
import { fieldName, inShared, personName } from "./inShared";
import { objectName } from "./objectName";
import { styleTitle } from "./styleTitle";
import { ENGLISH, useTexts } from "./texts";
import { writtenTexts } from "./written";

const src = join(__dirname, "..");
const sources = ts.sys.readDirectory(src, [".ts"], ["**/*.test.ts", "**/*.testutil.ts"], ["import/docx/**/*", "review/ooxml/importReview.ts"]).map((path) => readFileSync(path, "utf8"));
const inUkrainian = async (): Promise<void> => (await loadLanguage("uk"))();

/** The codes that stand in the code of the importer, as `warnings.add("code", …)`, `warn("code", …)` and `["code", "…"] as const`. */
const codes = [...new Set(sources.flatMap((text) => [
  ...[...text.matchAll(/\b(?:warnings\.add|warn)\(\s*(["`])([^"`]+)\1/g)].map((m) => m[2]!),
  ...[...text.matchAll(/= \["([a-z-]+)", "[^"]+"\] as const/g)].map((m) => m[1]!),
]))].flatMap((code) => (code === "${what}-anchored" ? ["images-anchored", "shapes-anchored"] : code === "review-${what}-format" ? ["section", "paragraph", "table"].map((w) => `review-${w}-format`) : [code]));
const said = (code: string): string => fileNotes[`fileNotes.${code}` as keyof typeof fileNotes] as string;

afterEach(() => useTexts(ENGLISH, {}));

describe("what the importer says about a file", () => {
  it("has a text for every code", () => {
    expect(codes.length).toBeGreaterThan(50);
    expect(codes.filter((code) => !said(code))).toEqual([]);
  });

  it("is in English what the importer says, word for word", () => {
    const code = sources.join("\n");
    const own = (text: string): string => text.split(/\{\w+\}/)[0]!.replaceAll('"', '\\"');
    const other = codes.filter((c) => !code.includes(said(c).split(/\{\w+\}/)[0]!) && !code.includes(own(said(c))));
    // These two are put together from "images" and "shapes".
    expect(other).toEqual(["images-anchored", "shapes-anchored"]);
    for (const c of codes) expect(warningText({ code: c, message: said(c).replace(/\{\w+\}/g, "x") })).toBe(said(c).replace(/\{\w+\}/g, "x"));
    expect(warningText({ code: "shape-skipped", message: "A grouped drawing without any supported member shapes was skipped." })).toBe("A grouped drawing without any supported member shapes was skipped.");
    expect(warningText({ code: "of-tomorrow", message: "Something new." })).toBe("Something new.");
  });

  it("is in Ukrainian, with what is filled in", async () => {
    await inUkrainian();
    for (const c of codes) expect(warningText({ code: c, message: said(c).replace(/\{\w+\}/g, "x") }), c).toMatch(/^[«\p{Script=Cyrillic}]/u);
    expect(warningText({ code: "media-unsupported", message: "Some images use formats browsers can't display (.pcx, typically metafiles) — skipped." })).toContain("(.pcx)");
    expect(warningText({ code: "shape-skipped", message: "A grouped drawing without any supported member shapes was skipped." })).toMatch(/^Фігуру/);
  });

  const at = (...places: AcceptedPlace[]): ReadonlyMap<string, AcceptedPlace> => new Map(places.map((p, i) => [String(i), p]));
  const accepted = [at("picture"), at("text-box", "text-box"), at("text-box", "picture", "picture", "other"), at("table-in-table", "earlier-header", "paragraph-break", "page-break", "equation", "field", "formatting")].map((m) => acceptedWarning(m)[0]!);

  it("says where tracked changes were accepted", async () => {
    for (const w of [...accepted, allAcceptedWarning(3, true), allAcceptedWarning(1, false)]) expect(warningText(w)).toBe(w.message);
    await inUkrainian();
    expect(warningText(accepted[0]!)).toBe("1 виправлення в цьому файлі не вдалося зберегти, його прийнято (щодо зображень).");
    expect(warningText(accepted[2]!)).toBe("4 виправлення в цьому файлі не вдалося зберегти, їх прийнято: 1 у текстових полях, 2 щодо зображень, 1 без місця в тексті.");
    expect(warningText(accepted[3]!)).not.toMatch(/[a-z]/i);
    expect(warningText(allAcceptedWarning(3, true))).toBe("Виправлення в цьому файлі (3) не вдалося прочитати, і їх усі прийнято. Коментарі пропущено.");
  });

  it("says why a file can't be opened", async () => {
    const errors = [
      new ImportError("NOT_ZIP", "Not a .docx file (zip container signature missing)."), new ImportError("ENCRYPTED", "Password-protected documents are not supported."),
      new ImportError("TOO_LARGE", "There is too much in it to be opened."), new ImportError("TOO_LARGE", "The file is too large when it is unpacked."),
      new ImportError("NO_DOCUMENT_PART", 'Main document part "word/document.xml" not found in the archive.'), new ImportError("MALFORMED_XML", "Failed to parse a.xml: odd\nend"), new Error("something else"),
    ];
    for (const e of errors) expect(whyNotOpened(e)).toBe(e.message);
    await inUkrainian();
    for (const e of errors.slice(0, -1)) expect(whyNotOpened(e), e.message).toMatch(/^\p{Script=Cyrillic}/u);
    expect(whyNotOpened(errors[5])).toContain("odd\nend");
    expect(whyNotOpened(errors[6])).toBe("something else");
  });
});

describe("what is only passed on in a document", () => {
  it("has its name in the language of the interface", async () => {
    for (const label of ["Chart", "Chart (Excel)", "Object (Foo)", "MathType 7"]) expect(objectName(label)).toBe(label);
    await inUkrainian();
    expect(["Chart (Excel)", "Object (Foo)", "SmartArt", "Picture (EMF)", "constructor"].map(objectName)).toEqual(["Діаграма (Excel)", "Об’єкт (Foo)", "SmartArt", "Зображення (EMF)", "constructor"]);
  });
});

describe("the styles that Word has itself", () => {
  const names = ["Normal", "heading 1", "Heading 3", "Heading", "toc 2", "TOC Heading", "Title", "Quote 2", "Мій стиль", "constructor", "toString"];
  it("are called as Word calls them in the language of the interface, and all others as they are", async () => {
    expect(names.map(styleTitle)).toEqual(names);
    await inUkrainian();
    expect(names.map(styleTitle)).toEqual(["Звичайний", "Заголовок 1", "Заголовок 3", "Heading", "Зміст 2", "Заголовок змісту", "Назва", "Quote 2", "Мій стиль", "constructor", "toString"]);
  });
});

describe("what the code says that the editor shares with the server", () => {
  const folder = join(src, "../../shared/src");
  const read = (name: string): string => readFileSync(join(folder, name), "utf8");

  it("has a text for every name of a suggestion", () => {
    const things = /const OBJECTS[^{]*\{([^}]*)\}/.exec(read("review/describe.ts"))![1]!.match(/"[^"]+"/g)!.map((t) => t.slice(1, -1));
    const nouns = [...new Set([...things, "text box"])];
    const titles = [...nouns, ...nouns.flatMap((n) => [`New ${n}`, `Deleted ${n}`]), "New footnote", "New endnote", "Deleted footnote", "Deleted endnote",
      ...writtenTexts("describe.ts", read("review/describe.ts")).filter((t) => !t.includes("{}") && !["New", "Deleted"].includes(t))];
    expect(titles.length).toBeGreaterThan(30);
    expect(titles.filter((t) => !Object.hasOwn(shared, `shared.${t}`))).toEqual([]);
    for (const [key, text] of Object.entries(shared)) expect(key).toBe(`shared.${text}`);
  });

  /** What is written into the document, a file or a query goes by the document. The rest is said by the editor. */
  const OF_THE_DOCUMENT = /^(citations|model)\/|^(captions|fieldEval|references|sound|toc|wordCount)\.ts$/;
  it("has no other texts for people", () => {
    const found = ts.sys.readDirectory(folder, [".ts"], ["**/*.test.ts", "**/*.testutil.ts"]).map((path) => path.slice(folder.length + 1).replaceAll("\\", "/"))
      .filter((name) => !OF_THE_DOCUMENT.test(name) && name !== "review/describe.ts").flatMap((name) => writtenTexts(name, read(name)));
    expect([...new Set(found)].sort()).toEqual(["Anonymous", "Column {}", "Field", "Letter {}", "Unknown author", "number of pages"]);
  });

  it("is in Ukrainian on the screen", async () => {
    await inUkrainian();
    expect([inShared("New row"), fieldName("{page}"), fieldName("{pages}"), inShared("toString")]).toEqual(["Новий рядок", "номер сторінки", "кількість сторінок", "toString"]);
    expect([{ firstName: "", lastName: "" }, { firstName: "Anonymous", lastName: "" }, { firstName: "Unknown", lastName: "author" }, { firstName: "Ada", lastName: "L" }].map(personName)).toEqual(["Анонім", "Анонім", "Невідомий автор", "Ada L"]);
  });
});
