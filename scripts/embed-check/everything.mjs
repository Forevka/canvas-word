// "Select all", by key and by button: a picture above the first line comes along.
import assert from "node:assert/strict";

export async function checkEverything(page, step) {
  await step("a picture above the first line is copied and cut with everything", async () => {
    await page.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="height:100vh"></div>`;
      window.c = new WordCanvas({ container: document.getElementById("c") });
      window.h = await c.whenReady();
      const canvas = Object.assign(document.createElement("canvas"), { width: 60, height: 30 });
      canvas.getContext("2d").fillRect(0, 0, 60, 30);
      const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
      const P = (id, text) => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
      window.fill = () => c.setDocument({
        section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
        blocks: [{ kind: "image", id: "logo", revision: 0, src: canvas.toDataURL(), widthPx: 60, heightPx: 30, align: "left" }, P("a", "Dear Ms Lindqvist,"), P("b", "Your shelves are ready.")],
      });
      window.kinds = () => h.getDocument().blocks.map((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text).join("") : b.kind));
      // The clipboard of the computer isn't touched.
      window.clip = (type, data = new DataTransfer()) => {
        document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData: data, bubbles: true, cancelable: true }));
        return data;
      };
      fill();
    });
    await page.locator('#c .cw-app [data-page="0"]').waitFor();
    await page.waitForTimeout(300);
    const letter = ["image", "Dear Ms Lindqvist,", "Your shelves are ready."];
    const { x, y } = await page.locator('#c .cw-app [data-page="0"]').boundingBox();
    const button = async () => {
      const ribbon = page.locator("#c .rib-panel.active");
      const all = ribbon.getByTitle("Select all (Ctrl+A)");
      if (!(await all.isVisible())) await ribbon.locator(".rib-fold", { hasText: "Editing" }).click(); // the group has no room
      await all.click();
    };
    for (const select of [() => page.keyboard.press("Control+a"), button]) {
      await page.mouse.click(x + 300, y + 170);
      await select();
      assert.deepEqual(await page.evaluate(() => {
        window.data = clip("cut");
        return kinds();
      }), [""]);
      await page.waitForTimeout(400);
      const pasted = await page.evaluate(async () => {
        clip("paste", window.data);
        await new Promise((done) => setTimeout(done, 400));
        return kinds();
      });
      assert.deepEqual(pasted.filter((k) => k !== ""), letter);
      await page.evaluate(() => fill());
      await page.waitForTimeout(200);
    }
  });
}
