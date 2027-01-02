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
  "editorApp.ts": ["Aa", "Ab", "Normal", "Check Box", "Drop-Down List", "Date", "Text", "Paragraph", "Page", "Table", "Shape", "Image", "Custom", "Yes, No, N/A", "Так, Ні, Не стосується", "this document", "the other document"],
  "child/childDocument.ts": ["Georgia, serif", "Head {}", "List item at level {}"], // a sample of a style
  "input/pasteHtml.ts": ["Consolas, monospace"],
  "sync/collab.ts": ["/docs/{}/changes?{}"],
};
/** These still have so many texts of their own. The numbers only go down: a file leaves the list once its texts are in a table. */
const NOT_YET: Readonly<Record<string, number>> = {
  "a11y/caret.ts": 3, "a11y/mirror.ts": 7, "a11y/shapeAnnounce.ts": 17, "commands.ts": 11, "compare/compareView.ts": 15, "compare/describe.ts": 23,
  "compare/openComparison.ts": 3, "editor/citations.ts": 1, "editor/commands.ts": 10, "editor/commentController.ts": 5,
  "editor/referenceCommands.ts": 3, "index.ts": 213, "input/bandHoverController.ts": 2, "input/imeProxy.ts": 3, "input/keymap.ts": 66,
  "input/objectController.ts": 1, "input/selectionController.ts": 1, "input/touchSelection.ts": 1, "mailMerge/finishDialog.ts": 27,
  "mailMerge/list.ts": 1, "mailMerge/mailings.ts": 8, "mailMerge/previewView.ts": 12, "mailMerge/recipientsDialog.ts": 32,
  "mailMerge/ruleDialog.ts": 14, "mailMerge/xlsx.ts": 6, "paint/renderer.ts": 5, "sync/SyncClient.ts": 6, "sync/backend.ts": 2,
  "ui/citations/citationBox.ts": 35, "ui/citations/parts.ts": 4, "ui/citations/sourceForm.ts": 83, "ui/citations/sourcesDialog.ts": 69,
  "ui/colourName.ts": 26, "ui/commandPalette.ts": 4, "ui/dateDialog.ts": 6, "ui/equationContextToolbar.ts": 7, "ui/equationEditor.ts": 26,
  "ui/fieldConstructor.ts": 50, "ui/floatingFormatBar.ts": 30, "ui/fontDialog.ts": 39, "ui/historyList.ts": 12, "ui/historyText.ts": 16,
  "ui/imageContextToolbar.ts": 7, "ui/inputDialog.ts": 2, "ui/insertMenuToolbar.ts": 2, "ui/languageDialog.ts": 8, "ui/layoutMenus.ts": 22,
  "ui/lazyDialog.ts": 1, "ui/linkContextToolbar.ts": 9, "ui/listContextToolbar.ts": 5, "ui/noteContextToolbar.ts": 7, "ui/organizePages.ts": 12,
  "ui/pageLayout.ts": 66, "ui/paragraphDialog.ts": 33, "ui/referenceDialogs.ts": 49, "ui/reviewContextToolbar.ts": 9, "ui/sdtInspector.ts": 37,
  "ui/settingsDialog.ts": 2, "ui/shapeContextToolbar.ts": 16, "ui/shapeSizePosition.ts": 13, "ui/shortcutsCheatsheet.ts": 35,
  "ui/styleEditorList.ts": 14, "ui/styleEditorTable.ts": 19, "ui/styleEditorText.ts": 31, "ui/styleManager.ts": 38, "ui/symbolPicker.ts": 12,
  "ui/tableContextToolbar.ts": 8, "ui/tableProperties.ts": 63, "ui/tocContextToolbar.ts": 4, "ui/tocProperties.ts": 15, "ui/touchBar.ts": 36,
  "ui/versionHistory.ts": 28, "ui/watermarkDialog.ts": 23, "ui/when.ts": 2, "ui/wordCount.ts": 19,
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
