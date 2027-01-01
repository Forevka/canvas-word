// The texts of the interface: none is missing in Ukrainian, and none is written into the code.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import ts from "typescript";
import { onlineBadge } from "../sync/onlineBadge";
import { english } from "./en";
import { say } from "./en/common";
import { loadLanguage } from "./language";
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
  /^(export|recalc|review\/ooxml)\//, // what is written into files goes by the document
  /^import\//, // warnings have a code; the editor says them in its own words
  /^(builder|clearscript|codegen|agent)\//, // for programs
  /^ui\/dev(panel\/|Panel\.ts$)/, // for developers of the editor, in English like the code
  /^(fidelity|fonts)\/|^media\/oldPictures/, // names of fonts and formats
  /^(main|everyPlace)\.ts$|(^|\/)test-/, // the demo, and help for tests
  /^texts\//,
];
/** What looks like a text and isn't one. */
const NOT_A_TEXT: Readonly<Record<string, readonly string[]>> = {
  "app/identityPopup.ts": ["Anonymous"], // the id is made from it
  "child/childDocument.ts": ["Georgia, serif", "Head {}", "List item at level {}"], // a sample of a style
  "input/pasteHtml.ts": ["Consolas, monospace"],
  "sync/collab.ts": ["/docs/{}/changes?{}"],
};
/** These still have texts of their own. Nothing is added here: a file leaves the list once its texts are in a table. */
const NOT_YET = new Set([
  "a11y/caret.ts", "a11y/mirror.ts", "a11y/shapeAnnounce.ts", "commands.ts", "compare/compareView.ts", "compare/describe.ts",
  "compare/openComparison.ts", "editor/commands.ts", "editor/commentController.ts", "editor/referenceCommands.ts", "editorApp.ts", "index.ts",
  "input/bandHoverController.ts", "input/imeProxy.ts", "input/keymap.ts", "input/objectController.ts", "input/selectionController.ts",
  "input/touchSelection.ts", "mailMerge/finishDialog.ts", "mailMerge/list.ts", "mailMerge/mailings.ts", "mailMerge/previewView.ts",
  "mailMerge/recipientsDialog.ts", "mailMerge/ruleDialog.ts", "mailMerge/xlsx.ts", "paint/renderer.ts", "sync/SyncClient.ts", "sync/backend.ts",
  "ui/citations/citationBox.ts", "ui/citations/parts.ts", "ui/citations/sourceForm.ts", "ui/citations/sourcesDialog.ts", "ui/colourName.ts",
  "ui/commandPalette.ts", "ui/dateDialog.ts", "ui/equationContextToolbar.ts", "ui/equationEditor.ts", "ui/fieldConstructor.ts",
  "ui/floatingFormatBar.ts", "ui/fontDialog.ts", "ui/historyList.ts", "ui/historyText.ts", "ui/imageContextToolbar.ts", "ui/inputDialog.ts",
  "ui/insertMenuToolbar.ts", "ui/languageDialog.ts", "ui/layoutMenus.ts", "ui/lazyDialog.ts", "ui/linkContextToolbar.ts", "ui/listContextToolbar.ts",
  "ui/noteContextToolbar.ts", "ui/organizePages.ts", "ui/pageLayout.ts", "ui/paragraphDialog.ts", "ui/referenceDialogs.ts",
  "ui/reviewContextToolbar.ts", "ui/sdtInspector.ts", "ui/settingsDialog.ts", "ui/shapeContextToolbar.ts", "ui/shapeSizePosition.ts",
  "ui/shortcutsCheatsheet.ts", "ui/styleEditorList.ts", "ui/styleEditorTable.ts", "ui/styleEditorText.ts", "ui/styleManager.ts", "ui/symbolPicker.ts",
  "ui/tableContextToolbar.ts", "ui/tableProperties.ts", "ui/tocContextToolbar.ts", "ui/tocProperties.ts", "ui/touchBar.ts", "ui/versionHistory.ts",
  "ui/watermarkDialog.ts", "ui/when.ts", "ui/wordCount.ts",
]);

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

describe("the code", () => {
  it("has no texts for people in it: they belong into src/texts", () => {
    const found = files
      .filter((f) => !NOT_THE_INTERFACE.some((r) => r.test(f.name)))
      .map((f) => [f.name, writtenTexts(f.name, f.read()).filter((text) => !NOT_A_TEXT[f.name]?.includes(text))] as const)
      .filter(([, texts]) => texts.length > 0);
    expect(Object.fromEntries(found.filter(([name]) => !NOT_YET.has(name)))).toEqual({});
    expect([...NOT_YET].filter((name) => !found.some(([f]) => f === name)), "done: take them out of NOT_YET").toEqual([]);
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
    expect(readTooEarly("a.ts", `const A = say("a.b"); const B = () => say("c.d");`)).toEqual([`say("a.b")`]);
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
      { locale: "not a language" },
      { locale: "pl", texts: { "common.close": 5, "common.cancel": null } as never },
    ]) {
      warn.mockClear();
      (await loadLanguage(wrong))();
      expect([say("common.close"), textLocale(), warn.mock.calls.length > 0]).toEqual(["Close", ENGLISH, true]);
    }
  });

  it("puts what is known into a text as it is", () => {
    const own = reader({ "a.b": "{name} has {n} of {n}", "a.c": { one: "{n} page", other: "{n} pages of {name}" } });
    expect(own("a.b", { name: "$& {n}", n: 1234.5 })).toBe("$& {n} has 1234.5 of 1234.5");
    expect([own("a.c", { n: 1, name: "x" }), own("a.c", { n: 0, name: "x" })]).toEqual(["1 page", "0 pages of x"]);
  });
});
