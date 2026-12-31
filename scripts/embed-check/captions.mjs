// The caption dialog: what stands between the numbers and before the text, and what it begins with.
import assert from "node:assert/strict";

export async function checkCaptions(page, step) {
  /** A document of a numbered heading and a picture, with the caret after the picture. */
  const open = async (heading, lang) => {
    await page.evaluate(async ([heading, lang]) => {
      document.body.innerHTML = `<div id="c" style="height:100vh"></div>`;
      window.c = new WordCanvas({ container: document.getElementById("c") });
      window.h = await c.whenReady();
      const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000", lang: { val: lang } };
      const P = (id, text, more) => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...more } });
      const picture = (id) => ({ kind: "image", id, revision: 0, src: "data:image/gif;base64,R0lGODlhAQABAIAAAP8AAP///yH5BAAAAAAALAAAAAABAAEAAAICRAEAOw==", widthPx: 200, heightPx: 60, align: "center" });
      const list = { listId: "headings", level: 0 };
      c.setDocument({
        section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
        lists: { headings: { id: "headings", levels: [{ format: "decimal", text: `${heading[0]} %1.`, indentLeftPx: 0, hangingPx: 0, start: 1 }] } },
        stylesheet: { defaultStyleId: "Normal", styles: [{ id: "Normal", name: "Normal", char: {}, para: {} }, { id: "Heading1", name: "heading 1", basedOn: "Normal", char: {}, para: { list } }] },
        blocks: [P("h", heading[1], { namedStyle: "Heading1", list }), picture("i"), P("p", ""), picture("j"), P("q", "")],
      });
    }, [heading, lang]);
    await page.locator('#c .cw-app [data-page="0"]').waitFor();
    await page.locator("#c [data-ribbon-tab]", { hasText: "References" }).click();
  };
  const dialog = page.locator(".cw-ref-modal");
  const field = (name) => dialog.getByLabel(name, { exact: true });
  const start = async (blockId) => {
    // Down the page until the caret is in that paragraph.
    const { x, y } = await page.locator('#c .cw-app [data-page="0"]').boundingBox();
    const there = () => page.evaluate(() => h.getSelection()?.focus.blockId);
    for (let down = 100; down < 400 && (await there()) !== blockId; down += 6) {
      await page.mouse.click(x + 100, y + down);
      await page.waitForTimeout(20);
    }
    assert.equal(await there(), blockId);
    await page.locator('#c [title^="Insert caption"]:visible').click();
    await dialog.waitFor();
  };
  const preview = () => dialog.locator(".cw-ref-prev").textContent();
  const insert = async () => {
    await dialog.getByRole("button", { name: "Insert" }).click();
    await dialog.waitFor({ state: "detached" });
  };
  const captions = () => page.evaluate(() => h.getDocument().blocks.filter((b) => b.style?.namedStyle === "Caption").map((b) => b.runs.map((r) => r.text).join("")));

  await step("a caption is as before until other separators are chosen, and the next one goes on with them", async () => {
    await open(["CHAPTER", "Bridges"], "en-US");
    await start("p");
    assert.equal(await field("Label").inputValue(), "Figure");
    await field("Text").fill("A bridge");
    assert.equal(await preview(), "Figure 1: A bridge");
    assert.equal(await field("Between the numbers").isVisible(), false);
    await dialog.getByRole("checkbox").check();
    assert.equal(await preview(), "Figure 1-1: A bridge");
    await field("Between the numbers").selectOption({ label: "Full stop" });
    await field("Before the text").selectOption({ label: "Dash" });
    assert.equal(await preview(), "Figure 1.1 – A bridge");
    await insert();
    await start("q");
    await dialog.getByRole("checkbox").check();
    await field("Text").fill("A tower");
    assert.equal(await preview(), "Figure 1.2 – A tower");
    await insert();
    assert.deepEqual(await captions(), ["Figure 1.1 – A bridge", "Figure 1.2 – A tower"]);
  });

  await step("a document in Ukrainian is offered its own labels and separators first", async () => {
    await open(["РОЗДІЛ", "Мости і вежі"], "uk-UA");
    await start("p");
    assert.deepEqual((await field("Label").locator("option").allTextContents()).slice(0, 3), ["Рис.", "Таблиця", "Figure"]);
    await dialog.getByRole("checkbox").check();
    await field("Text").fill("Міст");
    assert.equal(await preview(), "Рис. 1.1. Міст");
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/captions.png` });
    await insert();
    assert.deepEqual(await captions(), ["Рис. 1.1. Міст"]);
  });
}
