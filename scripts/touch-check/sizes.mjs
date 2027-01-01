// What opens from the bar for fingers: nothing to press is under 44 points or without a name,
// everything can be read, light and dark, and nothing is under the keyboard.
import assert from "node:assert/strict";
import { mountBar } from "./bar.mjs";

/** Runs in the page: what of the things to press that are in view is too small, or has no name. */
function tooSmall() {
  const found = [];
  for (const e of document.querySelectorAll('button, select, input, textarea, [role="menuitem"], [role="button"], [role="tab"], [role="option"]')) {
    if (e.closest(".cw-app") || e.type === "hidden" || e.type === "file" || e.type === "range") continue;
    const target = (/checkbox|radio/.test(e.type) && e.closest("label")) || e;
    target.scrollIntoView({ block: "nearest", inline: "nearest" });
    const r = target.getBoundingClientRect();
    const hit = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2);
    if (!r.width || !hit || !(target.contains(hit) || hit.contains(target))) continue;
    const name = (e.getAttribute("aria-label") || e.labels?.[0]?.textContent || e.textContent || e.title || document.getElementById(e.getAttribute("aria-labelledby"))?.textContent || "").trim();
    // A button that looks lower is pressed above and below as well.
    const more = getComputedStyle(e, "::before");
    const height = more.content !== "none" && more.position === "absolute" ? r.height - parseFloat(more.top) - parseFloat(more.bottom) : r.height;
    if (r.width < 43.5 || height < 43.5 || !name) found.push(`${e.tagName}.${e.className} "${name.slice(0, 30)}" ${Math.round(r.width)}x${Math.round(height)}`);
  }
  return found;
}

/** Runs in the page: text and icons too pale for what is behind them (4.5 to 1, and 3 to 1 for icons). */
function tooPale() {
  const colour = (c) => (([r, g, b, a = 1]) => [r, g, b, a])(c.match(/[\d.]+/g).map(Number));
  const over = ([r, g, b, a], under) => [r, g, b].map((v, i) => v * a + under[i] * (1 - a));
  const light = (c) => c.map((v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)).reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i], 0);
  const found = [];
  for (const e of document.querySelectorAll("body *")) {
    if (e.closest("svg, style, script, option, .cw-app, :disabled, [aria-disabled=true], .cw-avatar")) continue;
    const text = [...e.childNodes].filter((n) => n.nodeType === 3).map((n) => n.data.trim()).join("");
    const isField = e.matches("select, textarea, input:not([type=checkbox], [type=radio], [type=color], [type=range], [type=file])");
    const isIcon = !text && e.matches("button:has(svg)");
    if ((!text || /^[›·]$/.test(text)) && !isField && !isIcon) continue;
    const r = e.getBoundingClientRect();
    const css = getComputedStyle(e);
    const hit = document.elementFromPoint(r.left + Math.min(r.width / 2, 20), r.top + r.height / 2);
    if (!r.width || !hit || !(e.contains(hit) || hit.contains(e)) || css.opacity < 0.6 || css.visibility === "hidden") continue;
    let back = [255, 255, 255];
    const above = [];
    for (let n = e; n; n = n.parentElement) above.unshift(n);
    for (const n of above) back = over(colour(getComputedStyle(n).backgroundColor), back);
    const [a, b] = [light(over(colour(css.color), back)), light(back)];
    const contrast = (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
    if (contrast < (isIcon ? 3 : 4.45)) found.push(`${e.tagName}.${e.className} "${(text || e.value || e.ariaLabel || "").slice(0, 30)}" ${contrast.toFixed(1)}`);
  }
  return found;
}

/** Each with what shows that it is open. */
const TOOLS = [
  ["home.font.font-colour", ".cw-swatches"],
  ["home.paragraph.borders-shading", ".cw-pdlg-modal"],
  ["insert.tables.insert-table", ".cw-grid"],
  ["home.styles.manage-styles", ".cw-sm-modal"],
  ["insert.links.insert-remove-hyperlink", ".cw-pop .cw-dialog"],
  ["insert.equation.insert-equation", ".cw-eqe"],
  ["layout.page-setup.page-layout", ".cw-pl-modal"],
  ["layout.page-setup.columns", ".cw-menu"],
  ["review.comments.review-pane-comments-and-suggestions", ".cw-review.open"],
  ["home.editing.find-replace", ".cw-find"],
  ["view.navigator.navigator-headings-pages-objects-marks", ".cw-outline.open"],
  ["references.captions.cross-reference", ".cw-ref-modal"],
];

/** `size` is one of "phone", "phone sideways", "tablet" and "tablet sideways". */
export async function checkSizes({ page, step, at, size, shot }) {
  const name = (what) => `${at}: ${what}`;
  const mount = (theme) => page.evaluate((theme) => {
    // As a host does who has chosen one.
    document.documentElement.dataset.theme = theme;
    delete document.documentElement.dataset.themeAuto;
  }, theme).then(() => page.evaluate(mountBar, { touch: { bar: { opens: "writing" } } }));
  const open = async ([tool, shown]) => {
    await page.evaluate((tool) => {
      select(9, 13);
      ed.focus();
      const at = root.querySelector(`[data-ribbon-item^="${tool}"]`);
      (at.matches("button") ? at : [...at.querySelectorAll("button")].at(-1)).dispatchEvent(new MouseEvent("click", { bubbles: true, detail: 1 }));
    }, tool);
    await page.locator(shown).first().waitFor({ state: "visible", timeout: 15_000 });
  };
  const tools = size === "phone" ? TOOLS : TOOLS.slice(0, 4);

  for (const theme of ["light", "dark"]) {
    await step(name(`${theme}: what opens can be read, is large enough to press and has a name`), async () => {
      const wrong = [];
      const look = async (what) => {
        for (const w of [...await page.evaluate(tooPale), ...(theme === "light" ? await page.evaluate(tooSmall) : [])]) wrong.push(`${what}: ${w}`);
      };
      await mount(theme);
      await look("the bar");
      await page.locator('.cw-tb .cw-tb-btn[aria-label^="All tools"]').first().tap();
      await page.locator(".cw-tb-sheet").waitFor();
      await look("all tools");
      for (const tool of tools) {
        await mount(theme);
        await open(tool);
        await look(tool[0]);
        if (tool[0].endsWith("borders-shading")) await shot(`sizes-${theme}`);
      }
      assert.deepEqual(wrong, []);
    });
  }

  await step(name("a dialog and a message are in the part that the keyboard leaves"), async () => {
    await mount("light");
    const keyboard = { phone: 290, "phone sideways": 210, tablet: 330, "tablet sideways": 380 }[size];
    await open(["home.paragraph.borders-shading", ".cw-pdlg-modal"]);
    await page.evaluate((n) => keys(n, 30), keyboard);
    const seen = await page.evaluate(() => ({ dialog: box(".cw-pdlg-modal"), last: box(".cw-pdlg-foot button:last-child"), from: visualViewport.offsetTop, to: visualViewport.offsetTop + visualViewport.height }));
    assert(seen.dialog.top >= seen.from && seen.dialog.bottom <= seen.to, JSON.stringify(seen));
    assert(seen.last.bottom <= seen.to, "the button to close it with is hidden");
    if (size.startsWith("tablet")) {
      // Where somebody has put it, it stays while the text scrolls.
      await page.evaluate(() => keys(0));
      const put = await page.evaluate(async () => {
        const dialog = document.querySelector(".cw-pdlg-modal");
        dialog.style.top = `${innerHeight - 90}px`;
        app.scrollBy(0, 100);
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        return innerHeight - dialog.getBoundingClientRect().top;
      });
      assert.equal(Math.round(put), 90);
    }
    await page.keyboard.press("Escape");
    await page.evaluate(() => keys(0));
    await open(["insert.links.insert-remove-hyperlink", ".cw-pop .cw-dialog"]);
    await page.evaluate((n) => keys(n), keyboard);
    const link = await page.evaluate(() => ({ ...box(".cw-pop"), to: visualViewport.height, most: document.querySelector(".cw-pop").scrollHeight }));
    assert(link.top >= 0 && link.bottom <= link.to, JSON.stringify(link));
    await page.keyboard.press("Escape");
    // It says that there are no contents to update.
    await page.evaluate(() => root.querySelector('[data-ribbon-item="references.contents.update-contents"]').click());
    await page.locator(".cw-notices > *").waitFor();
    const notice = await page.evaluate(() => ({ notice: box(".cw-notices"), low: box(".cw-tb-low"), to: visualViewport.offsetTop + visualViewport.height }));
    assert(notice.notice.bottom <= (notice.low?.top ?? notice.to), JSON.stringify(notice));
  });

  await step(name("room that a host leaves under the editor doesn't bring a message over the bar"), async () => {
    await page.evaluate(mountBar, { html: `<div id="c" style="position:fixed;inset:0 0 34px"></div>`, touch: { bar: { opens: "writing" } } });
    await page.evaluate(() => root.querySelector('[data-ribbon-item="references.contents.update-contents"]').click());
    await page.locator(".cw-notices > *").waitFor();
    const at = await page.evaluate(() => ({ notice: box(".cw-notices").bottom, low: box(".cw-tb-low")?.top ?? innerHeight }));
    assert(at.notice <= at.low, JSON.stringify(at));
  });

  if (size !== "phone" && size !== "tablet") return;
  await step(name("nothing of the host and of an editor with the ribbon changes, and a message is seen in a long page"), async () => {
    // A dialog of the host's own, an editor with the ribbon, and one with the bar below it.
    const html = `<div role="dialog" id="own" class="cw-page" style="background:#fff"><h2>Ours</h2><label><input type="checkbox">One</label><button>OK</button></div>
      <div id="c2" style="height:420px"></div><div id="c" style="height:420px"></div><div style="height:1500px"></div>`;
    await page.evaluate(() => ((d) => ((d.theme = "dark"), delete d.themeAuto))(document.documentElement.dataset));
    const looks = () => page.evaluate(() => [...document.querySelectorAll("#own, #own *, #c2 .cw-toolbar, #c2 .cw-toolbar button, #c2 .cw-app")].map((e) => ((r, s) => [e.className, r.width, r.height, s.color, s.backgroundColor].join())(e.getBoundingClientRect(), getComputedStyle(e))));
    await page.evaluate(mountBar, { html, touch: { bar: false } });
    await page.evaluate(async () => {
      window.other = new WordCanvas({ container: document.getElementById("c2"), touch: { bar: false } });
      await other.whenReady();
      wc.destroy();
      await new Promise((r) => setTimeout(r, 300));
    });
    const before = await looks();
    await page.evaluate(async () => {
      window.wc = new WordCanvas({ container: document.getElementById("c"), touch: { bar: { opens: "writing" } } });
      await wc.whenReady();
    });
    await page.locator("#c .cw-tb").first().waitFor();
    assert.deepEqual(await looks(), before);
    assert.equal(await page.evaluate(() => document.documentElement.dataset.theme), "dark");
    await page.evaluate(() => {
      window.root = document.querySelector("#c .wordcanvas-root");
      scrollTo(0, 1300);
      root.querySelector('[data-ribbon-item^="mailings.finish.finish"]').dispatchEvent(new MouseEvent("click", { bubbles: true })); // says what it misses
    });
    await page.locator(".cw-notices > *").waitFor();
    const at = await page.evaluate(() => ({ ...box(".cw-notices"), to: innerHeight }));
    assert(at.top >= 0 && at.bottom <= at.to, JSON.stringify(at));
    await page.evaluate(() => wc.destroy());
    assert.deepEqual(await page.evaluate(() => [...document.querySelectorAll("#cw-touch-bar, #cw-touch-seen")].length + (document.documentElement.getAttribute("style") ?? "")), "0");
    await page.evaluate(() => other.destroy());
  });
}
