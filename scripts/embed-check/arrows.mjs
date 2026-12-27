// The arrow keys in a table that was just made.
import assert from "node:assert/strict";

export async function checkArrows(page, step) {
  await step("arrow down and up in a table go to the cell below and above", async () => {
    await page.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="height:100vh"></div>`;
      window.c = new WordCanvas({ container: document.getElementById("c") });
      window.h = await c.whenReady();
      const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
      const P = (id) => ({ kind: "paragraph", id, revision: 0, runs: [{ text: "", style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
      c.setDocument({
        section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
        blocks: [{ kind: "table", id: "t", revision: 0, rows: [0, 1, 2].map((r) => ({ cells: ["a", "b"].map((x) => ({ id: `c${x}${r}`, blocks: [P(`${x}${r}`)] })) })) }, P("after")],
      });
    });
    const sheet = page.locator('#c .cw-app [data-page="0"]');
    await sheet.waitFor();
    await page.waitForTimeout(300);
    const { x, y } = await sheet.boundingBox();
    await page.mouse.click(x + 120, y + 106);
    await page.waitForFunction(() => h.getSelection()?.focus.blockId === "a0");
    for (const [text, key] of [["a1", "ArrowDown"], ["a2", "ArrowDown"], ["a3", "Tab"], ["", "ArrowUp"], ["b2", "ArrowUp"], ["b1", "ArrowUp"]]) {
      await page.keyboard.type(text);
      await page.keyboard.press(key);
    }
    const cells = await page.evaluate(() => h.getDocument().blocks[0].rows.map((r) => r.cells.map((q) => q.blocks[0].runs.map((s) => s.text).join(""))));
    // Tab in the last row's first cell goes to its second, and from there up.
    assert.deepEqual(cells, [["a1", "b1"], ["a2", "b2"], ["a3", ""]]);
  });
}
