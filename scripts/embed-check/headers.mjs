// Headers and footers where a document has none: begun with a double-click in the margin, the
// ribbon or the menu, with pictures and tables in them, and gone again when nothing was put in.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";

const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAAEklEQVR4nGP4z8CAFWEXHbQSACj/P8Fu7N9hAAAAAElFTkSuQmCC", "base64");

const mount = async (page) => {
  await page.evaluate(async () => {
    document.body.innerHTML = `<div id="c" style="height:100vh"></div>`;
    window.c = new WordCanvas({ container: document.getElementById("c") });
    window.h = await c.whenReady();
    const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
    const P = (id, more) => ({ kind: "paragraph", id, revision: 0, runs: [{ text: id, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...more } });
    const section = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
    /** Three pages of one line each. */
    window.load = (bands) => c.setDocument({ section: { ...section, ...bands }, blocks: [P("one"), P("two", { pageBreakBefore: true }), P("three", { pageBreakBefore: true })] });
    const of = (blocks) => blocks.map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind === "table" ? `<${b.rows.map((r) => r.cells.map((x) => of(x.blocks)).join("|")).join("||")}>` : `[${b.kind}]`)).join("/");
    /** What is stored: null for a header that isn't there, with nothing in it too. */
    window.read = (band) => (h.getDocument().section[band]?.length ? of(h.getDocument().section[band]) : null);
    window.body = () => of(h.getDocument().blocks);
  });
};

export async function checkHeaders(page, step) {
  const { keyboard, mouse } = page;
  const read = (band) => page.evaluate((b) => read(b), band);
  const body = () => page.evaluate(() => body());
  const load = async (bands = {}) => {
    await page.evaluate((b) => load(b), bands);
    await page.locator('#c .cw-app [data-page="0"]').waitFor();
    await page.waitForTimeout(200);
  };
  /** A place on a page, in parts of its width and height, scrolled into view. */
  const at = async (n, y, x = 0.4) => {
    const sheet = page.locator(`#c .cw-app [data-page="${n}"]`);
    await sheet.evaluate((e, down) => e.scrollIntoView({ block: down ? "end" : "start" }), y > 0.5);
    await page.waitForTimeout(150);
    const r = await sheet.boundingBox();
    return [r.x + r.width * x, r.y + r.height * y];
  };
  const [TOP, BOTTOM] = [0.05, 0.95];
  const press = async (tab, title) => {
    await page.locator("#c").getByText(tab, { exact: true }).first().click();
    await page.locator("#c").getByTitle(title, { exact: true }).click();
  };
  const choose = (label) => page.locator("[role=menu]").getByText(label, { exact: true }).first().click();
  const picture = async () => {
    const [chooser] = await Promise.all([page.waitForEvent("filechooser"), press("Insert", "Insert image from your device")]);
    await chooser.setFiles({ name: "logo.png", mimeType: "image/png", buffer: PNG });
  };
  const waitFor = (band, text) => page.waitForFunction(([b, t]) => read(b) === t, [band, text]);

  await mount(page);

  await step("a double-click in the margin begins a header or footer, and Escape leads back", async () => {
    await load();
    await mouse.click(...(await at(0, 0.2)));
    await mouse.dblclick(...(await at(0, TOP)));
    assert.equal(await read("header"), null, "an empty header is in the document");
    await keyboard.type("Ours");
    assert.equal(await read("header"), "Ours");
    await keyboard.press("Escape");
    await keyboard.type("x");
    assert.match(await body(), /x/, "Escape doesn't lead back to the text");
    assert.equal(await read("header"), "Ours");

    await mouse.dblclick(...(await at(1, BOTTOM)));
    await keyboard.press("Escape");
    assert.equal(await read("footer"), null, "looking at the footer left one");
    await mouse.dblclick(...(await at(1, BOTTOM)));
    await keyboard.type("Foot");
    await keyboard.press("Control+z");
    assert.equal(await read("footer"), null, "undo leaves a footer");
    await keyboard.type("Again");
    assert.equal(await read("footer"), "Again", "nothing can be typed after undo");
    await keyboard.press("Escape");
  });

  await step("a header can be begun in a window as narrow as a phone's", async () => {
    await page.setViewportSize({ width: 390, height: 800 });
    await load();
    await mouse.dblclick(...(await at(0, TOP)));
    await keyboard.type("Small");
    assert.equal(await read("header"), "Small");
    await keyboard.press("Escape");
    await page.setViewportSize({ width: 1300, height: 800 });
  });

  await step("the ribbon and the menu begin a header, a footer and page numbers", async () => {
    await load();
    await mouse.click(...(await at(0, 0.2)));
    await press("Insert", "Header");
    await keyboard.type("Top");
    assert.equal(await read("header"), "Top");
    await press("Insert", "Page number");
    await choose("In the Footer");
    await page.waitForFunction(() => h.getDocument().section.footer?.length === 1);
    assert.deepEqual(await page.evaluate(() => [h.getDocument().section.footer[0].style.align, Object.values(h.getDocument().fields).map((f) => f.name).join()]), ["center", "PAGE"]);
    await keyboard.press("Escape");

    await load();
    await mouse.click(...(await at(1, BOTTOM)), { button: "right" });
    await choose("Add Footer");
    await keyboard.type("Low");
    assert.equal(await read("footer"), "Low");
    await keyboard.press("Escape");
    await keyboard.press("Shift+F10");
    await choose("Add Header");
    await keyboard.type("High");
    assert.equal(await read("header"), "High");
    await keyboard.press("Escape");

    await load();
    await mouse.click(...(await at(0, 0.2)));
    await keyboard.press("End");
    await keyboard.press("Enter");
    await keyboard.press("/");
    await choose("Footer");
    await keyboard.type("Slash");
    assert.equal(await read("footer"), "Slash");
    assert.equal(await body(), "one//two/three");
    await keyboard.press("Escape");
  });

  await step("pictures and tables go into a header, and what can't says so", async () => {
    await load();
    await mouse.dblclick(...(await at(0, TOP)));
    await picture();
    await waitFor("header", "[image]/");
    assert.equal(await body(), "one/two/three");
    await press("Insert", "Insert table");
    await page.getByLabel("2 × 1 table", { exact: true }).click();
    await waitFor("header", "[image]/<|>/");
    await keyboard.press("Control+Enter");
    await page.getByText("A page break isn't possible in a header or footer.").first().waitFor();
    assert.equal(await read("header"), "[image]/<|>/");

    // The picture is chosen with a click, and deleted.
    const [x, y] = await page.evaluate(() => {
      const { header, widthPx, heightPx } = __cw.editor.getLayoutTree().pages[0];
      const { x, y, image } = header.find((b) => b.image);
      return [(x + image.width / 2) / widthPx, (y + image.height / 2) / heightPx];
    });
    await mouse.click(...(await at(0, y, x)));
    await keyboard.press("Delete");
    assert.equal(await read("header"), "<|>/", "a click and Delete don't take the picture away");
    await keyboard.press("Control+z");
    assert.equal(await read("header"), "[image]/<|>/");
    await keyboard.press("Escape");
    await keyboard.press("Escape");
  });

  await step("the first page and even pages have headers of their own", async () => {
    await load({ headerFirst: [], headerEven: [] });
    for (const [n, text] of [[0, "First"], [1, "Even"], [2, "Odd"]]) {
      await mouse.dblclick(...(await at(n, TOP)));
      await keyboard.type(text);
      await keyboard.press("Escape");
    }
    assert.deepEqual([await read("headerFirst"), await read("headerEven"), await read("header")], ["First", "Even", "Odd"]);
  });

  await step("suggestions keep their marks in the text while a header is written, and in the header after that", async () => {
    await load();
    await page.evaluate(() => h.setMode("suggest"));
    await mouse.click(...(await at(0, 0.2)));
    await keyboard.type("new ");
    /** How many colored pixels there are in the margin above the text, and in the text. */
    const colored = () => page.evaluate(() => {
      const canvas = document.querySelector('#c .cw-app [data-page="0"] canvas') ?? document.querySelector('#c .cw-app canvas[data-page="0"]');
      const { data } = canvas.getContext("2d").getImageData(0, 0, canvas.width, canvas.height);
      const edge = Math.round((canvas.height * 94) / 1056) * canvas.width * 4;
      const counts = [0, 0];
      for (let i = 0; i < data.length; i += 4) if (Math.max(data[i], data[i + 1], data[i + 2]) - Math.min(data[i], data[i + 1], data[i + 2]) > 60) counts[i < edge ? 0 : 1]++;
      return counts;
    });
    await page.waitForTimeout(200);
    const [, marks] = await colored();
    assert(marks > 20, `no mark of the suggestion: ${marks}`);
    await mouse.dblclick(...(await at(0, TOP)));
    await keyboard.type("Ref");
    await page.waitForTimeout(200);
    assert((await colored())[1] >= marks / 2, "the marks in the text are gone while the header is written");
    await keyboard.press("Escape");
    await page.waitForTimeout(200);
    const [above, below] = await colored();
    assert.equal(below, marks, "the marks in the text are gone after a header");
    assert(above > 20, "the suggestion in the header has no mark");
    // In Word's file it is one, too.
    const [download] = await Promise.all([page.waitForEvent("download"), page.evaluate(() => document.querySelector("#c [title^='Export to .docx']").click())]);
    const headers = Object.entries(unzipSync(readFileSync(await download.path()))).filter(([name]) => /^word\/header\d+\.xml$/.test(name)).map(([, data]) => strFromU8(data));
    assert(headers.some((xml) => /<w:ins [^>]*>(?:(?!<\/w:ins>).)*Ref/s.test(xml)), `the suggestion in the header isn't one in the Word file: ${headers.join("\n")}`);
    await page.evaluate(() => (h.rejectAllSuggestions(), h.setMode("edit")));
  });

  await step("a header made while suggesting is a suggestion, and nobody makes one while viewing", async () => {
    await load();
    await page.evaluate(() => h.setMode("suggest"));
    await mouse.dblclick(...(await at(0, TOP)));
    await keyboard.type("Maybe");
    await keyboard.press("Escape");
    assert.equal(await read("header"), "Maybe");
    assert(await page.evaluate(() => h.getReview().suggestions.length > 0), "it isn't a suggestion");
    await page.evaluate(() => h.rejectAllSuggestions());
    assert.equal(await read("header"), null, "rejecting leaves a header");
    await page.evaluate(() => h.setMode("view"));
    await mouse.dblclick(...(await at(0, BOTTOM)));
    await keyboard.type("No");
    await page.evaluate(() => h.setMode("edit"));
    assert.equal(await read("footer"), null);
  });

  await page.evaluate(() => c.destroy());
}
