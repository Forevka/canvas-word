// The texts of the interface: none is missing in Ukrainian, and none is written into the code.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import ts from "typescript";
import { onlineBadge } from "../sync/onlineBadge";
import { english } from "./en";
import { say } from "./en/common";
import { loadLanguage } from "./language";
import { shortName } from "../ui/touchLayout";
import { ENGLISH, formatNumber, reader, textLocale, useTexts, type Plural, type Text } from "./texts";
import { ukrainian } from "./uk";
import { readTooEarly, writtenTexts } from "./written";

const src = join(__dirname, "..");
const files = ts.sys.readDirectory(src, [".ts"], ["**/*.test.ts", "**/*.testutil.ts"]).map((path) => ({
  name: path.slice(src.length + 1).replaceAll("\\", "/"),
  read: (): string => readFileSync(path, "utf8"),
}));

/** Nothing here is shown to people as the interface. */
const NOT_THE_INTERFACE: readonly RegExp[] = [
  /^(layout|mathml|model|perf|spellcheck)\//,
  /^(export|recalc)\//, // what is written into files goes by the document
  /^(import|review\/ooxml)\//, // the same; but the warnings about a file are shown, and are only in English so far
  /^(builder|clearscript|codegen|agent)\//, // for programs
  /^ui\/dev(panel\/|Panel\.ts$)/, // for developers of the editor, in English like the code
  /^(fidelity|fonts)\/|^media\/oldPictures/, // names of fonts and formats
  /^(main|everyPlace)\.ts$|(^|\/)test-/, // the demo, and help for tests
  /^texts\//,
];
/** What looks like a text and isn't one. */
const NOT_A_TEXT: Readonly<Record<string, readonly string[]>> = {
  "app/identityPopup.ts": ["Anonymous"], // the id is made from it
  // Glyphs, what goes into the document, and the names under which the inspector remembers its sections.
  "editorApp.ts": ["Aa", "Ab", "Normal", "Check Box", "Drop-Down List", "Date", "Text", "Paragraph", "Page", "Table", "Shape", "Image", "Custom", "AB", "Yes, No, N/A", "Так, Ні, Не стосується", "this document", "the other document"],
  "commands.ts": ["Key", "Digit", "Slash", "Period", "Comma", "Semicolon", "Quote", "Backslash", "Minus", "Equal", "Backquote"], // names of keys
  "editor/citations.ts": ["(citation)"],
  "compare/describe.ts": ["Normal"], // the style of text without one
  "sync/backend.ts": ["Bearer {}"],
  "mailMerge/finishDialog.ts": ["Word (.docx)"],
  "mailMerge/recipientsDialog.ts": ["Unicode (UTF-8)", "Unicode (UTF-16)", "Unicode (UTF-16, big-endian)"],
  "mailMerge/xlsx.ts": ["General", "Relationship", "Target"],
  "ui/fieldConstructor.ts": ["Roman", "I, II, III", "i, ii, iii", "Alpha"],
  "ui/pageLayout.ts": ["Custom"], // the value, not what is shown
  "ui/styleEditorList.ts": ["I, II, III", "i, ii, iii"],
  "ui/styleManager.ts": ["Georgia, serif", "New Table Style", "Copy", "New Character Style", "New Paragraph Style"], // part of the document
  "ui/symbolPicker.ts": ["Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings"],
  "ui/historyText.ts": ["Unknown"], // what some servers call somebody without a name
  "editor/commands.ts": ["Click or tap here to enter text.", "Choose an item.", "Click or tap to enter a date.", "Georgia, serif", "Heading{}", "Heading {}"],
  "editor/commentController.ts": ["Georgia, serif"],
  "editor/referenceCommands.ts": ["Equation"], // the label in a caption
  "index.ts": ["image", "equation", "table", "run", "cell", "row", "rect", "field", // what `inspect` calls things, for developers
    "Anonymous", "Esc", ' TOC \\o "1-3" \\h \\z ', "Arial, sans-serif", "Text", "Item 1", "Item 2", "Normal"],
  "input/keymap.ts": ["Normal", "Ctrl"],
  "ui/shortcutsCheatsheet.ts": ["Ctrl"],
  "ui/touchBar.ts": ["Word", '<span style="font-weight:600;font-size:17px">Aa</span>'],
  "child/childDocument.ts": ["Georgia, serif", "Head {}", "List item at level {}", "AaBbCcDd"], // a sample of a style
  "input/pasteHtml.ts": ["Consolas, monospace"],
  "sync/collab.ts": ["/docs/{}/changes?{}"],
};
/** These still have so many texts of their own. The numbers only go down: a file leaves the list once its texts are in a table. */
const NOT_YET: Readonly<Record<string, number>> = {
};

const placeholders = (text: string): string[] => [...new Set(text.match(/\{\w+\}/g) ?? [])].sort();
const forms = (text: Text): string[] => (typeof text === "string" ? [text] : Object.values(text as Plural));

afterEach(() => {
  useTexts(ENGLISH, {});
  vi.restoreAllMocks();
});

describe("the tables", () => {
  it("have every text in Ukrainian, and no other", () => {
    expect(Object.keys(ukrainian).sort()).toEqual(Object.keys(english).sort());
  });

  it("have the same names to fill in, and every plural form of Ukrainian", () => {
    for (const [key, text] of Object.entries(english) as [keyof typeof english, Text][]) {
      const own: Text = ukrainian[key];
      for (const form of forms(own)) {
        expect(form.trim(), key).not.toBe("");
        expect(placeholders(form), key).toEqual(placeholders(forms(text).at(-1)!));
      }
      expect(typeof own, key).toBe(typeof text);
      if (typeof own !== "string") expect(Object.keys(own).sort(), key).toEqual(["few", "many", "one", "other"]);
    }
  });

  it("use one apostrophe and one kind of quotes in Ukrainian", () => {
    for (const [key, text] of Object.entries(ukrainian)) for (const form of forms(text)) expect(form, key).not.toMatch(/['"ʼ“”]/);
  });
});

describe("the name of a tool without its explanation", () => {
  it("can be cut out of the Ukrainian text where it can out of the English one", () => {
    const whole = (Object.entries(english) as [keyof typeof english, Text][]).filter(([key, text]) => {
      const own: Text = ukrainian[key];
      // Of a message only a tool's name is ever cut.
      return typeof text === "string" && typeof own === "string" && !/[.!?]$/.test(text) && shortName(text) !== text && shortName(own) === own;
    });
    expect(whole.map(([key]) => key)).toEqual([]);
  });
});

describe("the code", () => {
  it("has no texts for people in it: they belong into src/texts", () => {
    const found = files
      .filter((f) => !NOT_THE_INTERFACE.some((r) => r.test(f.name)))
      .map((f) => [f.name, writtenTexts(f.name, f.read()).filter((text) => !NOT_A_TEXT[f.name]?.includes(text))] as const)
      .filter(([, texts]) => texts.length > 0);
    expect(Object.fromEntries(found.filter(([name]) => !(name in NOT_YET)))).toEqual({});
    expect(Object.fromEntries(found.filter(([name]) => name in NOT_YET).map(([name, texts]) => [name, texts.length]))).toEqual(NOT_YET);
  });

  it("asks for no text while it is loaded, as the language isn't known then", () => {
    expect(files.flatMap((f) => (/from "[./]+texts\/en\//.test(f.read()) ? readTooEarly(f.name, f.read()) : []))).toEqual([]);
  });

  it("is looked through properly", () => {
    const code = `
      import x from "./Some File";
      button("Close"); title = "Insert a row below"; const a = \`Page \${n} of \${m}\`; row("one more…");
      el.className = "cw-a cw-b"; el.style.cssText = "color: red; margin: 0"; if (e.key === "Enter") return;
      throw new Error("Nobody reads this"); console.warn("Nor this one"); say("common.close"); el.closest(".Some .thing");`;
    expect(writtenTexts("a.ts", code)).toEqual(["Close", "Insert a row below", "Page {} of {}", "one more…"]);
    const missed = ["Delete", "Home", "OK", "{} unsent changes", "{} words", "no results", "(optional)", "+ Add row", "<b>Who are you?</b>", "Fit to 100px wide"]
      .filter((text) => writtenTexts("a.ts", `f(\`${text.replaceAll("{}", "${n}")}\`)`).length === 0);
    expect(missed).toEqual([]);
    const small = `el("span", "cw-a", "to"); field.placeholder = at ? "continue" : "x"; b.setAttribute("aria-label", "close"); b.setAttribute("role", "button"); el("div", "box"); a.title = "https://a.b";`;
    expect(writtenTexts("a.ts", small)).toEqual(["to", "continue", "close"]);
    expect(readTooEarly("a.ts", `const A = say("a.b"); const B = () => say("c.d"); const C = [1].map(() => say("e.f")); const D = (() => say("g.h"))();`)).toEqual([`say("a.b")`, `say("e.f")`, `say("g.h")`]);
  });
});

describe("the language", () => {
  it("is English, until another one is chosen", async () => {
    expect(say("common.close")).toBe("Close");
    (await loadLanguage("uk"))();
    expect(say("common.close")).toBe("Закрити");
    expect(textLocale()).toBe("uk");
    (await loadLanguage("en"))();
    expect(say("common.close")).toBe("Close");
  });

  it("has the plural forms of Ukrainian", async () => {
    (await loadLanguage("uk"))();
    const texts = [1, 2, 5, 11, 21, 22, 1234].map((pending) => onlineBadge({ state: "offline", pending }).text.split("— ")[1]);
    expect(texts).toEqual(["1 ненадіслана зміна", "2 ненадіслані зміни", "5 ненадісланих змін", "11 ненадісланих змін", "21 ненадіслана зміна", "22 ненадіслані зміни", "1234 ненадіслані зміни"]);
  });

  it("takes single texts of the host, and keeps the others", async () => {
    (await loadLanguage({ locale: "uk-UA", texts: { "common.close": "Згорнути" } }))();
    expect([say("common.close"), say("common.cancel")]).toEqual(["Згорнути", "Скасувати"]);
    (await loadLanguage({ locale: "en", texts: { "common.close": "Shut" } }))();
    expect([say("common.close"), say("common.cancel")]).toEqual(["Shut", "Cancel"]);
  });

  it("can be one that the editor doesn't have: what is missing is in English, with its plural forms", async () => {
    (await loadLanguage({ locale: "pl", texts: async () => ({ "common.close": "Zamknij" }) }))();
    expect([say("common.close"), say("common.cancel"), onlineBadge({ state: "offline", pending: 2 }).text]).toEqual(["Zamknij", "Cancel", "Offline — 2 unsent changes"]);
    expect(formatNumber(1.5)).toBe("1,5");
  });

  it("stays English when the texts can't be loaded or the tag is none", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    for (const wrong of [
      { locale: "pl", texts: () => Promise.reject(new Error("no connection")) },
      { locale: "pl" },
      { locale: "pl", texts: { "common.close": { one: 5, other: "x" } } as never },
      { locale: "not a language" },
      { locale: "pl", texts: { "common.close": 5, "common.cancel": null } as never },
    ]) {
      warn.mockClear();
      (await loadLanguage(wrong))();
      expect([say("common.close"), textLocale(), warn.mock.calls.length > 0]).toEqual(["Close", ENGLISH, true]);
    }
  });

  it("doesn't wait for ever", async () => {
    vi.useFakeTimers();
    vi.spyOn(console, "warn").mockImplementation(() => {});
    const loading = loadLanguage({ locale: "pl", texts: () => new Promise(() => {}) });
    await vi.advanceTimersByTimeAsync(10_000);
    vi.useRealTimers();
    (await loading)();
    expect(say("common.close")).toBe("Close");
  });

  it("puts what is known into a text as it is", () => {
    const own = reader({ "a.b": "{name} has {n} of {n}", "a.c": { one: "{n} page", other: "{n} pages of {name}" } });
    expect(own("a.b", { name: "$& {n}", n: 1234.5 })).toBe("$& {n} has 1234.5 of 1234.5");
    expect([own("a.c", { n: 1, name: "x" }), own("a.c", { n: 0, name: "x" })]).toEqual(["1 page", "0 pages of x"]);
  });
});
