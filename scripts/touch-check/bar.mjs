// The tools for fingers: a bar at the top, one above the keyboard, and all of the ribbon behind "...".
import assert from "node:assert/strict";

/** Runs in the page before anything else. A browser without a phone has no keyboard of its own: `keys(290)`
 *  covers that much of the window, as on a phone, and `keys(290, 40)` also moves what is seen down by 40.
 *  `keys(331, 214, { isShifted: true })` moves it as Chrome on an iPhone did when that was measured (docs/MOBILE.md):
 *  the page counts as scrolled, and everything, also what is fixed, is that much higher by `getBoundingClientRect`. */
export function madeUpKeyboard() {
  const events = new EventTarget();
  let [covered, moved, shifted, right] = [0, 0, 0, 0];
  const real = { scrollY: Object.getOwnPropertyDescriptor(window, "scrollY"), innerHeight: Object.getOwnPropertyDescriptor(window, "innerHeight") };
  const full = () => real.innerHeight.get.call(window);
  const now = { height: () => full() - covered, width: () => innerWidth, scale: () => 1, offsetTop: () => moved, pageTop: () => (shifted ? scrollY : moved + scrollY), offsetLeft: () => 0, pageLeft: () => scrollX };
  const viewport = new Proxy(events, { get: (o, k) => (now[k] ? now[k]() : typeof o[k] === "function" ? o[k].bind(o) : o[k]) });
  Object.defineProperty(window, "visualViewport", { get: () => viewport });
  for (const name of ["scrollY", "pageYOffset"]) Object.defineProperty(window, name, { configurable: true, get: () => real.scrollY.get.call(window) + shifted });
  Object.defineProperty(window, "innerHeight", { configurable: true, get: () => full() - shifted });
  const up = (r) => (shifted ? new DOMRect(r.x, r.y - shifted, r.width, r.height) : r);
  for (const { prototype } of [Element, Range]) {
    const { getBoundingClientRect, getClientRects } = prototype;
    prototype.getBoundingClientRect = function () { return up(getBoundingClientRect.call(this)); };
    prototype.getClientRects = function () { const all = getClientRects.call(this); return shifted ? [...all].map(up) : all; };
  }
  for (const [{ prototype }, name] of [[MouseEvent, "clientY"], [MouseEvent, "y"], ...(window.Touch ? [[Touch, "clientY"]] : [])]) {
    const { get } = Object.getOwnPropertyDescriptor(prototype, name);
    Object.defineProperty(prototype, name, { configurable: true, get() { return get.call(this) - shifted; } });
  }
  for (const { prototype } of [Document, ShadowRoot]) {
    const { elementFromPoint } = prototype;
    prototype.elementFromPoint = function (x, y) { return elementFromPoint.call(this, x, y + shifted); };
  }
  const frames = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
  window.keys = async (height, by = 0, { isShifted = false } = {}) => {
    [covered, moved, right] = [height, by, height];
    // It comes in two steps: what is seen first, and then the page with everything in it.
    if (!isShifted) shifted = 0;
    events.dispatchEvent(new Event("resize"));
    if (isShifted) {
      shifted = by;
      window.dispatchEvent(new Event("scroll"));
    } else events.dispatchEvent(new Event("scroll"));
    await frames();
  };
  /** Only moves what is seen, as somebody does who drags on at the end of a page. */
  window.pan = async (by, { isShifted = false } = {}) => {
    moved = by;
    if (isShifted) shifted = by;
    (isShifted ? window : events).dispatchEvent(new Event("scroll"));
    await frames();
  };
  /** Goes to another app and back with the keyboard open, as Chrome on an iPhone tells of it: then `wrong` more can be seen than there is, until the next one. */
  window.away = async (wrong = 54.8) => {
    const before = right;
    let state = "visible";
    Object.defineProperty(document, "visibilityState", { configurable: true, get: () => state });
    Object.defineProperty(document, "hidden", { configurable: true, get: () => state === "hidden" });
    const told = (height) => {
      covered = height;
      events.dispatchEvent(new Event("resize"));
    };
    told(before - 71); // the browser's own buttons go first
    window.dispatchEvent(new Event("blur"));
    state = "hidden";
    document.dispatchEvent(new Event("visibilitychange", { bubbles: true }));
    told(0);
    window.dispatchEvent(new Event("focus"));
    state = "visible";
    document.dispatchEvent(new Event("visibilitychange", { bubbles: true }));
    await new Promise((r) => setTimeout(r, 100)); // as it was measured
    told(before - wrong);
    await frames();
  };
  /** From here on the window is told of a field that gets the focus without "preventScroll". */
  window.scrolledTo = [];
  const { focus } = HTMLElement.prototype;
  HTMLElement.prototype.focus = function (o) {
    if (!o?.preventScroll && this.matches("input, textarea, [contenteditable]")) scrolledTo.push(this.className || this.tagName);
    return focus.call(this, o);
  };
}

/** Runs in the page: a document of three pages with a word to select, and what the checks ask for. */
export async function mountBar({ html = `<div id="c" style="position:fixed;inset:0"></div>`, host, empty, inShadow, ...options } = {}) {
  window.wc?.destroy();
  await keys(0);
  scrollTo(0, 0); // WebKit keeps it when the page gets shorter
  document.body.innerHTML = html;
  document.querySelector("dialog:not([data-late])")?.showModal();
  window.pressed = [];
  // Functions can't be handed over from outside the page.
  const own = !host ? {} : {
    customizeRibbon(api) {
      api.addTab({ id: "own", label: "Our office" });
      api.addGroup("own", { id: "own.letters", label: "Letters" });
      api.addButton("own.letters", { id: "own.sign", icon: "<b>S</b>", tooltip: "Send for signature", onClick: () => pressed.push("sign") });
      api.addButton("own.letters", { id: "own.upper", label: "Capitals", tooltip: "All in capitals", onClick: () => pressed.push("upper") });
      api.addButton("home.font", { id: "own.in-home", label: "Our font", tooltip: "The font of our office", onClick: () => pressed.push("font") });
      api.removeGroup("home.clipboard");
      api.removeTab("mailings");
      api.removeGroup("review.comments");
      api.removeItem("file.export.export-to-pdf");
    },
  };
  if (options.touch?.bar?.forReaders) options.touch.bar.forReaders = options.touch.bar.forReaders.map((b) => ({ ...b, onClick: () => pressed.push(b.id) }));
  // In a web component, in #host.
  const shadow = inShadow && document.getElementById("host").attachShadow({ mode: "open" });
  const inside = shadow && shadow.appendChild(Object.assign(document.createElement("div"), { style: "height:100%" }));
  window.wc = new WordCanvas({ container: inside || document.getElementById("c"), documentTitle: "Plan for the week", ...own, ...options });
  window.h = await wc.whenReady();
  window.ed = __cw.editor;
  const doc = h.getDocument();
  const p = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length);
  const { textColor, ...plain } = p.runs[0].style;
  const P = (id, text) => ({ ...p, id, style: { namedStyle: "Normal" }, runs: text ? [{ ...p.runs[0], style: { ...plain, fontSizePx: 16, bold: false }, text }] : [] });
  await wc.setDocument({ ...doc, header: undefined, footer: undefined, headerFooter: undefined, blocks: empty ? [P("first", "")] : Array.from({ length: 90 }, (_, i) => P(i ? `line${i}` : "first", `Words in line ${i} of the plan.`)) });
  h = await wc.whenReady();
  window.ed = __cw.editor;
  if (shadow) shadow.prepend(...[...document.querySelectorAll("style")].filter((s) => !s.id.startsWith("cw-touch")).map((s) => s.cloneNode(true)));
  window.root = (shadow || document).querySelector(".wordcanvas-root");
  window.app = root.querySelector(".cw-app");
  const isSeen = (e) => !!e && e.getClientRects().length > 0 && getComputedStyle(e).visibility !== "hidden";
  window.names = (bar) => [...root.querySelectorAll(`.cw-tb-${bar} .cw-tb-btn`)].filter(isSeen).map((b) => b.getAttribute("aria-label").replace(/^(Style|Font|Font size): .*/, "$1"));
  window.box = (s) => ((e) => (isSeen(e) ? (({ top, bottom, left, right, width, height }) => ({ top, bottom, left, right, width, height }))(e.getBoundingClientRect()) : null))(root.querySelector(s) ?? document.querySelector(s));
  window.field = () => root.querySelector('[aria-label="Document editor"]');
  window.state = () => ({
    top: names("top"), low: names("low"), sheet: isSeen(root.querySelector(".cw-tb-sheet")), ribbon: isSeen(root.querySelector(".cw-toolbar")), status: isSeen(root.querySelector(".cw-statusbar")), ruler: isSeen(root.querySelector(".cw-ruler-row")),
    isInText: document.activeElement === field(), keyboard: field().getAttribute("inputmode"), selection: ed.getSelection(),
  });
  window.rows = () => [...root.querySelectorAll(".cw-tb-list .cw-tb-row")].filter(isSeen).map((r) => (r.querySelector("span:not([aria-hidden])")?.textContent ?? "").trim());
  window.select = (from, to) => ed.setSelection({ anchor: { blockId: "first", offset: from }, focus: { blockId: "first", offset: to } });
  window.isBold = () => h.getDocument().blocks[0].runs.some((r) => r.style.bold && r.text.trim() === "line");
  while (options.touch?.bar !== false && options.view?.toolbar !== false && !root.querySelector(".cw-tb")) await new Promise((r) => setTimeout(r, 20));
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
}

/** `size` is one of "phone", "phone sideways", "tablet" and "tablet sideways". */
export async function checkBar({ page, step, at, size, shot }) {
  const isTablet = size.startsWith("tablet");
  const isSideways = size === "phone sideways";
  const KEYS = { phone: 290, "phone sideways": 210, tablet: 330, "tablet sideways": 380 }[size];
  const name = (what) => `${at}: ${what}`;
  const restart = (options) => page.evaluate(mountBar, options);
  const state = () => page.evaluate(() => state());
  const until = (fn, arg) => {
    const { stack } = new Error();
    return page.waitForFunction(fn, arg, { timeout: 15_000 }).catch(async () => {
      await shot("bar-failed");
      throw Object.assign(new Error(`never came true: ${fn}`), { stack: stack.split("\n").slice(2).join("\n") });
    });
  };
  const tap = (label) => page.locator(`.cw-tb .cw-tb-btn[aria-label^="${label}"]`).first().tap();
  const write = async () => {
    await page.evaluate(() => select(3, 3));
    if (isTablet) await page.evaluate(() => ed.focus());
    else await tap("Edit");
    await until(() => state().isInText);
    await page.evaluate((n) => keys(n), KEYS);
  };
  /** The sheet, by the button that opens all of it. A phone takes its keyboard away then. */
  const openAll = async () => {
    await tap("All tools");
    await until(() => state().sheet);
    if (!isTablet) await page.evaluate(() => keys(0));
  };

  await step(name("a document opens to be read, with a bar instead of the ribbon"), async () => {
    await restart();
    const now = await state();
    assert.deepEqual([now.ribbon, now.status, now.ruler, now.sheet], [false, false, false, false]);
    assert.deepEqual(now.low, []);
    if (isTablet) assert.deepEqual(now.top, ["Undo", "Redo", "Style", "Font", "Font size", "Bold", "Italic", "Underline", "Font colour", "Bulleted list", "Numbered list", "Insert", "Find", "All tools"]);
    else assert.deepEqual(now.top, ["Undo", "Redo", "Find", "Edit", "All tools"]);
    const [bar, pages] = await page.evaluate(() => [box(".cw-tb-top"), box(".cw-app")]);
    assert.equal(bar.height, isTablet ? 52 : 44);
    assert(pages.height >= page.viewportSize().height - bar.height - 1, `the text has ${pages.height} points`);
    assert(await page.evaluate(() => root.scrollWidth <= root.clientWidth && [...root.querySelectorAll(".cw-tb")].every((b) => b.scrollWidth <= b.clientWidth)), "a bar is wider than the editor");
    await shot("bar-read");
    // A tap to look at something doesn't call the keyboard up.
    const { x, y } = await page.evaluate(() => ((select(3, 3), (r) => ({ x: r.left, y: r.top + 5 }))(ed.getSelectionAnchorRect())));
    await page.touchscreen.tap(x, y);
    await until(() => state().isInText);
    assert.equal((await state()).keyboard, isTablet ? "text" : "none");
    if (isTablet) return;
    await page.waitForTimeout(600); // or the next one is the second of two
    await page.touchscreen.tap(x + 30, y);
    await page.touchscreen.tap(x + 30, y);
    await until(() => state().keyboard === "text" && state().low.length > 0);
  });

  await step(name("while somebody writes the bar is above the keyboard, and the caret stays in view"), async () => {
    await restart();
    await write();
    let now = await state();
    assert.equal(now.keyboard, "text");
    if (isSideways) assert.deepEqual([now.top, now.low], [[], ["Undo", "Style", "Bold", "Italic", "Underline", "Font colour", "Bulleted list", "Numbered list", "Insert image from your device", "New comment", "Insert", "All tools", "Font and paragraph", "Hide the keyboard"]]);
    else if (!isTablet) assert.deepEqual([now.top, now.low], [["Done", "Undo", "Redo", "Find", "All tools"], ["Style", "Bold", "Italic", "Font colour", "Bulleted list", "Insert", "Font and paragraph"]]);
    const places = () => page.evaluate(() => ({ top: box(".cw-tb-top"), low: box(".cw-tb-low"), app: box(".cw-app"), caret: box(".cw-caret"), from: visualViewport.offsetTop, to: visualViewport.offsetTop + visualViewport.height }));
    for (const moved of isTablet ? [0] : [0, 60, 0]) {
      await page.evaluate(([n, by]) => keys(n, by), [KEYS, moved]);
      const p = await places();
      if (p.low) assert(Math.abs(p.low.bottom - p.to) < 1, `the bar ends at ${p.low.bottom}, the keyboard begins at ${p.to}`);
      if (p.top) assert(Math.abs(p.top.top - p.from) < 1, `the bar begins at ${p.top.top}, what is seen at ${p.from}`);
      if (!moved) assert(p.caret.top >= p.app.top && p.caret.bottom <= (p.low?.top ?? p.to) + 1, `the caret is hidden: ${JSON.stringify(p)}`);
    }
    await shot("bar-write");
    // At the end of the document as well.
    await page.keyboard.press("Control+End");
    await page.keyboard.type("The end");
    await until(() => ((c, a, l) => c && c.top >= a.top && c.bottom <= (l?.top ?? visualViewport.height) + 1)(box(".cw-caret"), box(".cw-app"), box(".cw-tb-low")));
    await page.evaluate(() => keys(0));
    const p = await places();
    if (p.low) assert(Math.abs(p.low.bottom - page.viewportSize().height) < 1, "the bar doesn't come down with the keyboard");
    if (isTablet) return;
    await tap(isSideways ? "Hide the keyboard" : "Done");
    now = await state();
    assert.deepEqual([now.isInText, now.keyboard, now.low], [false, "none", []]);
  });

  await step(name("a tap on a button keeps the selection and the keyboard, and says what is on"), async () => {
    await restart();
    await write();
    await page.evaluate(() => select(9, 13)); // the word "line"
    const same = async (what) => {
      const { isInText, selection } = await state();
      assert.deepEqual([isInText, selection.anchor.offset, selection.focus.offset], [true, 9, 13], what);
    };
    await page.evaluate(() => {
      window.left = 0;
      field().addEventListener("blur", () => left++);
    });
    await tap("Bold");
    await until(() => isBold() && root.querySelector(".cw-tb-btn[aria-label=Bold]").getAttribute("aria-pressed") === "true");
    await same("bold");
    await tap("Bold");
    await until(() => !isBold() && root.querySelector(".cw-tb-btn[aria-label=Bold]").getAttribute("aria-pressed") === "false");
    await tap("Style");
    const list = page.locator(".cw-menu-touch [role=menuitem]", { hasText: /^Heading 1/ });
    await list.waitFor();
    const [menu, button, seen] = await page.evaluate(() => [box(".cw-menu-touch"), box(".cw-tb-chip"), visualViewport.height]);
    assert(menu.top >= 0 && menu.bottom <= seen, `the list goes under the keyboard: ${JSON.stringify(menu)}`);
    if (!isSideways) assert(menu.bottom <= button.top || menu.top >= button.bottom, "the list is over its button");
    await list.tap();
    await until(() => h.getDocument().blocks[0].style.namedStyle === "Heading1" && /Heading 1/.test(root.querySelector(".cw-tb-chip").textContent));
    await same("a style");
    await tap("Font colour");
    await page.locator(".cw-pop").waitFor();
    const pop = await page.evaluate(() => [box(".cw-pop"), visualViewport.height]);
    assert(pop[0].top >= 0 && pop[0].bottom <= pop[1], `the colours go under the keyboard: ${JSON.stringify(pop)}`);
    await shot("bar-colours");
    await page.locator('.cw-pop [title="#ff0000"], .cw-pop [aria-label*="ff0000"]').first().tap();
    await until(() => h.getDocument().blocks[0].runs.some((r) => /ff0000/i.test(r.style.color ?? "")));
    await same("a colour");
    await tap("Undo");
    await until(() => !h.getDocument().blocks[0].runs.some((r) => /ff0000/i.test(r.style.color ?? "")));
    assert.equal(await page.evaluate(() => left), 0, "the keyboard would have closed");
    if (size !== "phone") return;
    // In the lower half several things can be chosen, one after the other.
    await tap("Font and paragraph");
    for (const tool of ["Italic", "Underline"]) await page.locator(`.cw-tb-sheet button.rib-btn[title^=${tool}]`).tap();
    await until(() => ((r) => r?.style.italic && r.style.underline)(h.getDocument().blocks[0].runs.find((r) => r.text === "line")));
    assert((await state()).sheet);
    await shot("bar-letters");
    await same("in the sheet");
    assert.equal(await page.evaluate(() => left), 0, "the sheet closed the keyboard");
    await tap("Font and paragraph");
    assert.equal((await state()).sheet, false);
  });

  await step(name('everything of the ribbon is behind "...", by its tab and by search'), async () => {
    await restart();
    await write();
    await openAll();
    if (!isTablet) assert.equal((await state()).isInText, false, "the keyboard is over the list");
    await shot("bar-all");
    const all = await page.evaluate(() => rows());
    assert.deepEqual(all, ["Save", "Download", "Comments and suggestions", "Inspector", "Mode", "File", "Home", "Insert", "Layout", "References", "Mailings", "Review", "View"]);
    // What the ribbon has, tab by tab.
    const missing = [];
    const search = page.locator(".cw-tb-search");
    for (const tab of all.slice(5)) {
      await page.locator(".cw-tb-list .cw-tb-row", { hasText: new RegExp(`^${tab}$`) }).tap();
      const tools = await page.evaluate(() => {
        const panel = root.querySelector(".cw-tb-sheet .rib-panel.active");
        const all = [...panel.querySelectorAll("button, select, input")].filter((e) => !e.closest(".cw-off, .rib-gallery") && e.style.display !== "none" && !e.matches(".rib-fold, [type=file]"));
        const width = root.querySelector(".cw-tb-sheet").clientWidth;
        return all.map((e) => ((r) => ({ name: e.title || e.getAttribute("aria-label") || e.textContent, shown: r.width > 0 && r.left >= 0 && r.height >= 44 && e.scrollWidth <= width, words: (e.dataset.name ?? "") + e.textContent, isArrow: !!e.previousElementSibling && e.children.length === 1 && !!e.querySelector(".caret") && !e.textContent.trim(), field: e.tagName !== "BUTTON" }))(e.getBoundingClientRect()));
      });
      assert(tools.length > 0, `${tab} is empty`);
      for (const t of tools) if (!t.shown || (!t.words.trim() && !t.isArrow && !t.field)) missing.push(`${tab}: ${JSON.stringify(t)}`);
      await page.locator('.cw-tb-sheet [aria-label="All tools"]').tap();
      for (const t of tools.slice(0, 40)) {
        if (!t.name.trim()) continue;
        await search.fill(t.name.split(" (")[0].split(" — ")[0]);
        if (!(await page.evaluate(() => rows().length))) missing.push(`search: ${t.name}`);
      }
      await search.fill("");
    }
    assert.deepEqual(missing, []);
    await search.fill("no such tool");
    assert.match(await page.locator(".cw-tb-list").textContent(), /No tool has this name/);
    // One that is found is used at once, or shown where it opens a list.
    await search.fill("page br");
    await shot("bar-search");
    const before = await page.evaluate(() => h.getDocument().blocks.length);
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: "Page break" }).first().tap();
    await until((n) => !state().sheet && state().isInText && h.getDocument().blocks.length > n, before);
    await openAll();
    await search.fill("margins");
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: "argins" }).first().tap();
    await page.getByText("Page layout", { exact: true }).waitFor();
    assert.equal((await state()).sheet, false);
    await page.getByRole("button", { name: "Cancel" }).tap();
    await openAll();
    await search.fill("change case");
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: "Change case" }).first().tap();
    await page.locator(".cw-menu-touch, .cw-pop").first().waitFor();
    while (await page.locator(".cw-menu-touch, .cw-pop").count()) await page.keyboard.press("Escape"); // it listens a moment after it has opened
    if ((await state()).sheet) await page.locator(".cw-tb-sheet [aria-label=Close]").tap();
    // What is typed into a field that a tool opened isn't for the text, and a font that is chosen is seen.
    await page.evaluate(() => select(3, 9));
    await openAll();
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Home$/ }).tap();
    const words = () => page.evaluate(() => JSON.stringify(h.getDocument().blocks.map((b) => b.runs?.map((r) => r.text))));
    const text = await words();
    await page.locator('.cw-tb-sheet [data-ribbon-item="home.editing.find-replace"]').first().tap();
    await until(() => !state().sheet && document.activeElement.tagName === "INPUT");
    await page.keyboard.type("budget");
    assert.equal(await words(), text, "the word to search for went into the document");
    await page.keyboard.press("Escape");
    await openAll();
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Home$/ }).tap();
    await page.locator('.cw-tb-sheet [data-ribbon-item="home.font.font-family"]').selectOption({ index: 1 });
    await until(() => !state().sheet);
    // In a table there is a tab more, first of all.
    await page.evaluate(async () => {
      const doc = h.getDocument();
      const cell = (id) => ({ id: `c-${id}`, blocks: [{ ...doc.blocks[0], id, runs: [{ ...doc.blocks[0].runs[0], text: "cell" }] }] });
      await wc.setDocument({ ...doc, blocks: [{ kind: "table", id: "table", revision: 0, rows: [{ cells: [cell("x1"), cell("x2")] }] }, ...doc.blocks] });
      __cw.editor.setSelection({ anchor: { blockId: "x1", offset: 1 }, focus: { blockId: "x1", offset: 1 } });
    });
    await until(() => [...root.querySelectorAll(".rib-tab-ctx")].some((t) => getComputedStyle(t).display !== "none"));
    await openAll();
    assert.match((await page.evaluate(() => rows()))[0], /Table/);
  });

  await step(name("searching stays above the keyboard, and the panels don't cover each other"), async () => {
    for (const writes of isTablet ? [true] : isSideways ? [false] : [false, true]) {
      await restart();
      if (writes) await write();
      await tap("Find");
      await until(() => document.activeElement.getAttribute("aria-label") === "Find");
      for (const moved of isTablet ? [0] : [0, 60]) {
        await page.evaluate(([n, by]) => keys(n, by), [KEYS, moved]);
        const [panel, top, low, app, from, to] = await page.evaluate(() => [box(".cw-float-panel"), box(".cw-tb-top"), box(".cw-tb-low"), box(".cw-app"), visualViewport.offsetTop, visualViewport.offsetTop + visualViewport.height]);
        assert(panel.top >= (top?.bottom ?? from) && panel.bottom <= (low?.top ?? to), `the search is at ${panel.top} to ${panel.bottom}, and seen is ${top?.bottom ?? from} to ${low?.top ?? to}`);
        if (!isTablet) assert(app.top >= panel.bottom, "the search is over the text");
      }
      await page.keyboard.type("line 50");
      await until(() => ed.getSelection()?.anchor.blockId === "line50" || /1\/1/.test(document.querySelector(".cw-float-panel").textContent));
      await shot("bar-find");
      await page.locator(".cw-float-panel [title^=Close]").tap();
      await until(() => !box(".cw-float-panel") && root.querySelector(".cw-workarea").style.paddingTop === "");
      assert.equal((await state()).keyboard, writes ? "text" : "none");
    }
    // Neither over what the sheet has at its top, nor over the panels at the side.
    if (!isSideways) {
      await tap("Find");
      await openAll();
      assert.equal(await page.evaluate(() => box(".cw-float-panel")), null, "the search is over the sheet");
      await page.locator(".cw-tb-sheet [aria-label=Close]").tap();
    }
    await restart();
    for (const [row, panel, other] of [["Comments and suggestions", ".cw-review.open", ".cw-inspector.open"], ["Inspector", ".cw-inspector.open", ".cw-review.open"], ["Comments and suggestions", ".cw-review.open", ".cw-inspector.open"]]) {
      await openAll();
      await page.locator(".cw-tb-list .cw-tb-row", { hasText: new RegExp(`^${row}`) }).tap();
      await until((p) => box(p), panel);
      if (isTablet) break;
      assert.equal(await page.evaluate((p) => box(p), other), null);
      await tap("Find");
      const [find, side] = await page.evaluate((p) => [box(".cw-float-panel"), box(p)], panel);
      assert(side.top >= find.bottom, "the search is over the panel at the side");
      await page.locator(".cw-float-panel [title^=Close]").tap();
    }
    if (isSideways) {
      // The bars are away while one searches. What is at the caret changes meanwhile, and they fit again after it.
      await restart({ host: true, touch: { bar: { pinned: "own.sign", opens: "writing" } } });
      await page.setViewportSize({ width: 667, height: page.viewportSize().height });
      await openAll();
      await page.locator(".cw-tb-search").fill("find");
      await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Find/ }).first().tap();
      await until(() => box(".cw-float-panel") && !box(".cw-tb-low"));
      await page.keyboard.type("line 50");
      await page.keyboard.press("Enter");
      await page.locator(".cw-float-panel [title^=Close]").tap();
      await until(() => box(".cw-tb-low") && ((b) => b.right <= innerWidth && b.width >= 44)([...root.querySelectorAll(".cw-tb-low .cw-tb-btn")].at(-1).getBoundingClientRect()));
      await page.setViewportSize({ width: 750, height: page.viewportSize().height });
    }
    if (isTablet) {
      // With a keyboard: to the bar, along it, and back.
      await restart();
      await page.evaluate(() => (select(3, 3), ed.focus()));
      await page.keyboard.press("Alt+F10");
      await until(() => document.activeElement.matches(".cw-tb-chip"));
      await page.keyboard.press("ArrowRight");
      assert.match(await page.evaluate(() => document.activeElement.getAttribute("aria-label")), /^Font/);
      await page.keyboard.press("Escape");
      await until(() => state().isInText);
    }
  });

  await step(name("what a host adds, leaves out and keeps in view is the same here"), async () => {
    await restart({ host: true, touch: { bar: { pinned: "own.sign" } } });
    await tap("Send for signature");
    assert.deepEqual(await page.evaluate(() => pressed), ["sign"]);
    await write();
    await tap("Send for signature");
    assert.deepEqual(await page.evaluate(() => pressed), ["sign", "sign"]);
    assert(!(await state()).low.includes("New comment"));
    await openAll();
    const all = await page.evaluate(() => rows());
    assert(all.includes("Our office") && all.includes("Send for signature") && !all.includes("Mailings") && all.includes("Comments and suggestions"), JSON.stringify(all));
    assert.match(await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Download/ }).textContent(), /DownloadWord, web page$/);
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: /^Our office$/ }).tap();
    await shot("bar-host");
    await page.locator(".cw-tb-sheet button", { hasText: "Capitals" }).tap();
    assert.deepEqual(await page.evaluate(() => pressed), ["sign", "sign", "upper"]);
    await openAll();
    await page.locator(".cw-tb-search").fill("our office");
    await page.locator(".cw-tb-list .cw-tb-row", { hasText: "The font of our office" }).tap();
    assert.equal(await page.evaluate(() => pressed.at(-1)), "font");
    await openAll();
    await page.locator(".cw-tb-search").fill("format painter");
    assert.deepEqual(await page.evaluate(() => rows()), [], "a group that the host took out can be found");
  });

  await step(name("who only reads, and who only looks, gets what they may do"), async () => {
    await restart({ readonly: true, host: true, touch: { bar: { pinned: "own.sign", forReaders: [{ id: "own.copy", label: "Save to my files" }] } } });
    let now = await state();
    assert.deepEqual([now.top, now.low, now.ribbon], [["Find", "All tools"], [], false]);
    assert.match(await page.locator(".cw-tb-top").textContent(), /You can read/);
    await openAll();
    assert.deepEqual(await page.evaluate(() => rows()), ["Find", "Headings and pages", "Zoom", "Word count", "Save to my files"]);
    const zoom = await page.evaluate(() => ed.getZoom());
    await page.locator('.cw-tb-row [aria-label="Zoom in"]').tap();
    await until((z) => ed.getZoom() > z && parseInt(root.querySelector(".cw-tb-row small").textContent) === Math.round(ed.getZoom() * 100), zoom);
    await shot("bar-reader");
    await page.locator(".cw-tb-row", { hasText: "Save to my files" }).tap();
    assert.deepEqual(await page.evaluate(() => pressed), ["own.copy"]);
    const wasOpen = await page.evaluate(() => !!box(".cw-outline.open")); // where there is room it is, to begin with
    await openAll();
    await page.locator(".cw-tb-row", { hasText: "Headings and pages" }).tap();
    await until((was) => !!box(".cw-outline.open") !== was, wasOpen);
    // Somebody who may write looks at it in the mode for that.
    await restart({ mode: "view" });
    now = await state();
    assert.deepEqual([now.top, now.low], [["Find", "All tools"], []]);
    await openAll();
    await page.locator(".cw-tb-sheet select.cw-mode-select").selectOption("edit");
    await until((name) => state().top.includes(name), isTablet ? "Bold" : "Edit");
  });

  await step(name("a host can keep the ribbon, have none, or open a document to write"), async () => {
    await restart({ touch: { bar: false } });
    let now = await state();
    assert.deepEqual([now.ribbon, now.status, now.top, now.keyboard], [true, true, [], "text"]);
    await restart({ view: { toolbar: false } });
    now = await state();
    assert.deepEqual([now.ribbon, now.status, now.top, now.keyboard], [false, true, [], "text"]);
    await restart({ touch: { bar: { opens: "writing" } } });
    now = await state();
    assert.equal(now.keyboard, "text");
    if (!isTablet) assert(now.low.includes("Bold"));
    await restart({ empty: true });
    // There is nothing to read in an empty document.
    await page.touchscreen.tap(...(await page.evaluate(() => ((b) => [b.left + b.width / 2, b.top + b.height / 2])(box(".cw-app")))));
    await until(() => state().keyboard === "text" && state().isInText);
  });

  await step(name("in an editor as tall as its document the bars are where one looks"), async () => {
    await restart({ html: `<div style="height:200px">Above</div><div id="c"></div><div style="height:900px">Below</div>` });
    await write();
    for (const y of [0, 700, 300]) {
      await page.evaluate(async ([y, n]) => (scrollTo(0, y), await keys(n)), [y, KEYS]);
      const [top, low, editor, seen] = await page.evaluate(() => [box(".cw-tb-top"), box(".cw-tb-low"), box(".wordcanvas-root"), visualViewport.height]);
      if (top) assert(Math.abs(top.top - Math.max(0, editor.top)) < 1, `scrolled to ${y} the bar at the top is at ${top.top}`);
      if (low) assert(Math.abs(low.bottom - Math.max(Math.min(seen, editor.bottom), editor.top + 100)) < 1, `scrolled to ${y} the other one is at ${low.bottom}, and ${seen} is seen`);
    }
  });

  await step(name("in a web component the bar is styled and works as well"), async () => {
    await restart();
    await page.evaluate(async () => {
      wc.destroy();
      await keys(0);
      document.body.innerHTML = `<div id="host" style="position:fixed;inset:0"></div>`;
      const shadow = document.getElementById("host").attachShadow({ mode: "open" });
      shadow.innerHTML = `<div id="c" style="height:100%"></div>`;
      shadow.prepend(...[...document.querySelectorAll("style")].filter((s) => s.id !== "cw-touch-bar").map((s) => s.cloneNode(true)));
      window.wc = new WordCanvas({ container: shadow.getElementById("c") });
      await wc.whenReady();
      window.root = shadow.querySelector(".wordcanvas-root");
    });
    await until(() => box(".cw-tb-top"));
    if (!isTablet) {
      await page.locator(".cw-tb [aria-label=Edit]").tap();
      await until(() => root.getRootNode().activeElement?.getAttribute("aria-label") === "Document editor" && names("low").includes("Bold"));
      await page.evaluate((n) => keys(n), KEYS);
      assert.equal(await page.evaluate(() => Math.round(box(".cw-tb-low").bottom - visualViewport.height)), 0);
    }
    await page.locator('.cw-tb [aria-label="All tools"]').tap();
    await until(() => box(".cw-tb-sheet") && box(".cw-tb-row").height >= 44);
    if (!isTablet) assert.equal(await page.evaluate(() => root.getRootNode().activeElement), null, "the keyboard is over the list");
  });

  await step(name("turned, it is laid out anew and the caret stays"), async () => {
    await restart();
    await write();
    await page.evaluate(() => keys(0));
    const { width, height } = page.viewportSize();
    const was = await page.evaluate(() => root.dataset.cwBar);
    await page.setViewportSize({ width: height, height: width });
    await until((to) => root.dataset.cwBar === to, { phone: "sideways", sideways: "phone", tablet: "tablet" }[was]);
    const now = await state();
    assert.deepEqual([now.isInText, now.selection.focus.offset, now.ribbon], [true, 3, false]);
    await page.setViewportSize({ width, height });
    await until((to) => root.dataset.cwBar === to, was);
    // In a part of the screen as well: what matters most stays in view, and what had to go comes back.
    await restart({ host: true, touch: { bar: { pinned: "own.sign", opens: "writing" } } });
    const all = await state();
    for (const [w, tools] of isTablet ? [[620, null], [width, all]] : [[320, null], [width, all]]) {
      await page.setViewportSize({ width: w, height });
      await until((w) => root.clientWidth === w, w);
      await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
      const now = await state();
      const out = await page.evaluate(() => [...root.querySelectorAll(".cw-tb:not([hidden]) .cw-tb-btn:not(.cw-tb-out)")].filter((b) => b.getBoundingClientRect().right > innerWidth + 0.5 || b.getBoundingClientRect().width < (b.matches(".cw-tb-chip") ? 30 : 44)).map((b) => b.title));
      assert.deepEqual(out, [], `off the screen, or too small, at ${w} points`);
      for (const name of ["Send for signature", "All tools", "Bold", "Insert"]) assert([...now.top, ...now.low].includes(name), `${name} is missing at ${w} points`);
      if (tools) assert.deepEqual([now.top, now.low], [tools.top, tools.low]);
    }
    // What is being looked for stays there.
    await openAll();
    await page.locator(".cw-tb-search").fill("table");
    await page.setViewportSize({ width: height, height: width });
    await until((was) => root.dataset.cwBar !== was || was === "tablet", was);
    assert.deepEqual([(await state()).sheet, await page.locator(".cw-tb-search").inputValue()], [true, "table"]);
    await page.setViewportSize({ width, height });
  });

  await step(name("if the bar can't be loaded the ribbon is there, and a tap calls the keyboard up"), async () => {
    await page.route(/touchBar/, (r) => r.abort());
    await page.reload();
    await until(() => window.WordCanvas);
    await page.evaluate(async () => {
      document.body.innerHTML = `<div id="c" style="position:fixed;inset:0"></div>`;
      window.wc = new WordCanvas({ container: document.getElementById("c") });
      await wc.whenReady();
    });
    await until(() => document.querySelector(".cw-toolbar").getClientRects().length > 0 && document.querySelector('[aria-label="Document editor"]').getAttribute("inputmode") === "text");
    await page.unroute(/touchBar/);
  });

  await page.evaluate(() => wc.destroy());
  assert.equal(await page.evaluate(() => document.querySelectorAll(".cw-tb, .cw-tb-sheet").length), 0, "something stayed behind");
}

/** With a mouse as the main way to point nothing is different, however narrow it is. */
export async function checkNoBar(browser, origin, step) {
  const page = await browser.newPage({ viewport: { width: 1366, height: 768 } });
  await page.addInitScript(madeUpKeyboard);
  await page.goto(origin);
  await page.waitForFunction(() => window.WordCanvas);
  await step("laptop with a touch screen: the ribbon stays, also in a narrow window", async () => {
    for (const width of [1366, 700, 420]) {
      await page.setViewportSize({ width, height: 768 });
      await page.evaluate(mountBar, { touch: { bar: false } });
      const as = await page.evaluate(() => [root.className, JSON.stringify(box(".cw-toolbar")), JSON.stringify(box(".cw-app"))]);
      await page.evaluate(async () => {
        wc.destroy();
        window.wc = new WordCanvas({ container: document.getElementById("c"), documentTitle: "Plan for the week" });
        await wc.whenReady();
        window.root = document.querySelector(".wordcanvas-root");
        await new Promise((r) => setTimeout(r, 300));
      });
      const now = await page.evaluate(() => [root.className, JSON.stringify(box(".cw-toolbar")), JSON.stringify(box(".cw-app")), document.querySelectorAll(".cw-tb").length]);
      assert.deepEqual(now, [...as, 0], `${width} points wide`);
      assert(!await page.evaluate(() => [...document.querySelectorAll("style")].some((s) => s.textContent.includes("--cw-seen-top"))), "the sizes for fingers are there too");
    }
  });
}
