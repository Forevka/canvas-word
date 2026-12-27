// A template's placeholders in a table: what is typed over one stays in its cell.
import assert from "node:assert/strict";

export async function checkPlaceholders(page, step) {
  await step("what is typed over a placeholder in a table, or beside one, stays in its cell", async () => {
    await page.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="height:100vh"></div>`;
      window.c = new WordCanvas({ container: document.getElementById("c") });
      window.h = await c.whenReady();
      const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
      const P = (id, text, sdt) => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: sdt ? { ...style, sdtPath: [sdt] } : style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
      const row = (n, label, prompt) => ({ cells: [{ id: `l${n}`, blocks: [P(`label${n}`, label)] }, { id: `c${n}`, blocks: [P(`value${n}`, prompt, prompt && `s${n}`)] }] });
      const control = { type: "richText", placeholder: true, temporary: true };
      c.setDocument({
        section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
        sdts: { s0: control, s1: control, s2: control },
        blocks: [{ kind: "table", id: "t", revision: 0, columnFractions: [0.4, 0.6], rows: [row(0, "Date", "[Day month year]"), row(1, "Chair", "[Name]"), row(2, "Minutes", "[Name]"), row(3, "Guests", "")] }, P("after", "")],
      });
      window.values = () => h.getDocument().blocks[0].rows.map((r) => r.cells.map((x) => x.blocks.map((b) => b.runs.map((q) => q.text).join("")).join("/")).join(": "));
    });
    const sheet = page.locator('#c .cw-app [data-page="0"]');
    await sheet.waitFor();
    await page.waitForTimeout(200);
    const { x, y } = await sheet.boundingBox();
    // Down the second column until the caret is in that cell.
    const click = async (id) => {
      for (let down = 100; down < 260; down += 6) {
        await page.mouse.click(x + 96 + 265, y + down);
        if ((await page.evaluate(() => h.getSelection()?.focus.blockId)) === id) return;
        await page.waitForTimeout(20);
      }
      assert.fail(`no place in ${id}`);
    };
    await click("value1");
    await page.keyboard.type("Ines Dahl");
    await click("value3");
    await page.keyboard.type("Bo");
    await click("value2");
    await page.keyboard.type("Greta");
    assert.deepEqual(await page.evaluate(() => values()), ["Date: [Day month year]", "Chair: Ines Dahl", "Minutes: Greta", "Guests: Bo"]);
  });
}
