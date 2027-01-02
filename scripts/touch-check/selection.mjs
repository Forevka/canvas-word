// Selecting with a finger: holding, the two handles, the menu at the text, copying and pasting.
import assert from "node:assert/strict";

/** Runs in the page: a document with paragraphs, a table and more pages, and what the checks ask for. */
async function mountText({ html = `<div id="c" style="position:fixed;inset:0"></div>`, ...options } = {}) {
  window.wc?.destroy();
  await window.keys?.(0); // what an earlier step has left
  scrollTo(0, 0); // WebKit keeps it when the page gets shorter
  document.body.innerHTML = html;
  document.querySelector("dialog:not([data-late])")?.showModal();
  window.notices = [];
  window.wc = new WordCanvas({ container: document.getElementById("c"), view: { zoom: 1 }, ...options });
  window.h = await wc.whenReady();
  const doc = h.getDocument();
  const p = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length);
  const { textColor, ...plain } = p.runs[0].style;
  const P = (id, text) => ({ ...p, id, style: { namedStyle: "Normal" }, runs: text ? [{ ...p.runs[0], style: { ...plain, fontSizePx: 16, bold: false }, text }] : [] });
  const cell = (id, text) => ({ id: `c-${id}`, blocks: [P(id, text)] });
  const table = { kind: "table", id: "table", revision: 0, rows: [0, 1, 2].map((r) => ({ cells: [0, 1, 2].map((c) => cell(`cell${r}${c}`, `Cell${r}${c} here`)) })) };
  const blocks = [
    P("first", "Rooms are shared by two. Whoever would like a room alone writes that in the list until Friday, and we ask the hotel what it costs."),
    P("empty", ""),
    P("second", "On Tuesday we walk to the lake. Those who prefer to stay can use the quiet room."),
    table,
    { ...doc.blocks.find((b) => b.kind === "image" && !b.anchor), id: "picture", widthPx: 120, heightPx: 80, align: "left" },
    ...Array.from({ length: 90 }, (_, i) => P(`line${i}`, `Line number ${i} with some words in it.`)),
  ];
  await wc.setDocument({ ...doc, header: undefined, footer: undefined, headerFooter: undefined, section: { ...doc.section, pageWidthPx: 366, pageHeightPx: 620, marginPx: { top: 70, right: 24, bottom: 50, left: 24 } }, blocks });
  h = await wc.whenReady();
  window.ed = __cw.editor;
  window.app = document.querySelector("#c .cw-app");
  /** Scrolls, and waits until the page knows: a finger that is put down before that would seem to scroll. */
  window.scrollDown = (by) =>
    new Promise((done) => {
      const was = app.scrollTop;
      app.addEventListener("scroll", () => frames2().then(done), { once: true });
      app.scrollTop += by;
      if (app.scrollTop === was) frames2().then(done);
    });
  window.frames2 = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
  window.menu = () => {
    const m = [...document.querySelectorAll(".cw-touch-menu")].find((e) => e.offsetParent !== null || getComputedStyle(e).display !== "none");
    return m ? [...m.children].filter((b) => !b.hidden).map((b) => b.getAttribute("aria-label")) : null;
  };
  /** The middle of a letter, in the window. */
  window.at = (blockId, offset) => {
    const was = ed.getSelection();
    const cells = ed.getCellSelectionRect?.();
    const place = (o) => (ed.setSelection({ anchor: { blockId, offset: o }, focus: { blockId, offset: o } }), ed.getSelectionAnchorRect());
    const [a, b] = [place(offset), place(offset + 1)];
    if (!cells) ed.setSelection(was);
    return [Math.abs(b.top - a.top) < 2 ? (a.left + b.left) / 2 : a.left + 2, a.top + a.height / 2];
  };
  window.selected = () => {
    const texts = ed.getSelectedRanges().map(({ para, start, end }) => para.runs.map((r) => r.text).join("").slice(start, end));
    const s = ed.getSelection();
    return { s: s && [s.anchor.blockId, s.anchor.offset, s.focus.blockId, s.focus.offset], cells: !!ed.getCellSelectionRect(), texts };
  };
  window.knob = (which) => {
    const r = document.querySelector(`.cw-touch-handle-${which}`)?.lastElementChild?.getBoundingClientRect();
    return r?.width ? [r.left + r.width / 2, r.top + r.height / 2] : null;
  };
  // What answers to a finger is loaded by itself, also after every `setDocument`. Before that, a finger that rests is a tap.
  window.fingersCount = async () => {
    while (matchMedia("(pointer: coarse)").matches && options.touch?.selection !== false && !(document.querySelector(".cw-touch-menu") && (options.touch?.bar === false || options.view?.toolbar === false || document.querySelector(".cw-tb")))) await new Promise((r) => setTimeout(r, 20));
  };
  await fingersCount();
  await new Promise((r) => setTimeout(r, 100));
}
export { mountText };

const wait = (page, fn, arg) =>
  page.waitForFunction(fn, arg, { timeout: 15_000 }).catch(async (error) => {
    throw new Error(`never came true: ${fn} (the menu: ${JSON.stringify(await page.evaluate(() => menu()).catch(() => "?"))}) ${error.message.split("\n")[0]}`);
  });

/** `fingers`: press, move and lift. `restart`: opens the document anew, with these options. */
export async function checkSelection({ page, step, fingers, engine, at, shot }) {
  const restart = (options) => page.evaluate(mountText, options);
  const place = (id, offset) => page.evaluate(([id, offset]) => window.at(id, offset), [id, offset]);
  const seen = () => page.evaluate(() => ({ ...selected(), menu: menu(), start: knob("start"), end: knob("end"), focus: document.activeElement.getAttribute("aria-label"), top: app.scrollTop }));
  const hold = async (point) => {
    await fingers.press([point]);
    await page.waitForTimeout(560); // how long a finger rests is what is measured here
    await fingers.lift();
  };
  /** Holds, and waits for the menu. */
  const holdFor = async (point) => (await hold(point), await wait(page, () => menu()), seen());
  const pull = async (from, to, { steps = 8, rest } = {}) => {
    await fingers.press([from]);
    for (let i = 1; i <= steps; i++) {
      await fingers.move([[from[0] + ((to[0] - from[0]) * i) / steps, from[1] + ((to[1] - from[1]) * i) / steps]]);
      await page.evaluate(() => frames2());
    }
    if (rest) await rest();
    await fingers.lift();
  };
  /** Pulls a handle so that its end of the selection comes to a point of the text. */
  const pullTo = async (which, point, options) => {
    const [knob, line] = await page.evaluate((which) => {
      const [stem] = document.querySelector(`.cw-touch-handle-${which}`).children;
      const r = stem.getBoundingClientRect();
      return [window.knob(which), [r.left + r.width / 2, r.top + r.height / 2]];
    }, which);
    await pull(knob, [point[0] + knob[0] - line[0], point[1] + knob[1] - line[1]], options);
  };
  const near = (a, b, far, what) => assert(a && b && Math.hypot(a[0] - b[0], a[1] - b[1]) < far, `${what}: ${JSON.stringify([a, b])}`);
  const press = (item) => page.locator(`.cw-touch-menu [data-item=${item}]`).tap();
  /** It listens for keys a moment after it has opened. */
  const closeMore = async () => {
    while (await page.locator(".cw-menu").count()) await page.keyboard.press("Escape");
  };
  const name = (what) => `${at}: ${what}`;

  await step(name("holding a word selects it, with two handles and the menu, and leaves the keyboard alone"), async () => {
    await restart();
    const [word, before, after] = [await place("first", 12), await place("first", 10), await place("first", 15)];
    await page.evaluate(() => document.activeElement?.blur());
    const top = await page.evaluate(() => app.scrollTop);
    await fingers.press([word]);
    await wait(page, () => selected().texts[0] === "shared" && knob("start"));
    assert.equal((await seen()).menu, null, "the menu is under the finger");
    await fingers.lift();
    await wait(page, () => menu());
    const now = await seen();
    assert.deepEqual([now.texts, now.top], [["shared"], top]);
    assert.deepEqual(now.menu, ["Cut", "Copy", "Paste", "Comment", "More"]);
    assert.notEqual(now.focus, "Document editor", "the keyboard opened");
    near(now.start, before, 60, "the handle at the start");
    near(now.end, after, 60, "the handle at the end");
    const box = await page.evaluate(() => [...document.querySelectorAll(".cw-touch-menu button")].filter((b) => b.offsetParent || b.offsetWidth).map((b) => ((r) => [r.left, r.right, r.top, r.width, r.height, innerWidth])(b.getBoundingClientRect())));
    for (const [left, right, y, w, h, width] of box) assert(left >= 0 && right <= width && y >= 0 && w >= 44 && h >= 44, `a button of the menu: ${JSON.stringify([left, right, y, w, h])}`);
    assert(await page.evaluate(() => ![...document.querySelectorAll(".cw-fmtbar")].some((b) => getComputedStyle(b).display !== "none")), "the bar for a mouse is there as well");
    await shot("word");
    // Where it is too narrow for all of it, the rest is behind the last one.
    const size = page.viewportSize();
    await page.setViewportSize({ width: 280, height: size.height });
    await wait(page, () => menu() && !menu().includes("Comment"));
    assert.deepEqual((await seen()).menu, ["Cut", "Copy", "Paste", "More"]);
    await press("more");
    await wait(page, () => [...document.querySelectorAll(".cw-menu-touch [role=menuitem]")].some((r) => r.textContent.trim() === "Comment"));
    await page.setViewportSize(size);
  });

  await step(name("held and moved, it goes on word by word"), async () => {
    await restart();
    const [from, to] = [await place("first", 12), await place("first", 72)];
    await fingers.press([from]);
    await wait(page, () => selected().texts[0] === "shared");
    for (let i = 1; i <= 6; i++) await fingers.move([[from[0] + ((to[0] - from[0]) * i) / 6, from[1] + ((to[1] - from[1]) * i) / 6]]);
    await fingers.lift();
    await wait(page, () => menu());
    const { s, texts } = await seen();
    assert.deepEqual(s.slice(0, 3), ["first", 10, "first"]);
    assert(s[3] >= 72 && /\w$/.test(texts[0]) && /^\W/.test(await page.evaluate((n) => h.getDocument().blocks[0].runs[0].text.slice(n), s[3])), `it ends within a word: ${texts[0]}`);
  });

  await step(name("the handles go over lines and past each other, and the page stays"), async () => {
    await restart();
    const points = Object.fromEntries(await Promise.all([["word", "first", 12], ["down", "first", 72], ["up", "first", 2]].map(async ([k, id, o]) => [k, await place(id, o)])));
    const { top } = await holdFor(points.word);
    await pullTo("end", points.down);
    await wait(page, () => menu());
    let now = await seen();
    assert.deepEqual([now.s[0], now.s[1], now.s[2], now.top], ["first", 10, "first", top]);
    assert(Math.abs(now.s[3] - 72) <= 1, JSON.stringify(now.s));
    await shot("lines");
    await pullTo("end", points.up);
    await wait(page, () => menu());
    now = await seen();
    assert.deepEqual([now.s[0], now.s[1], now.s[2], now.top], ["first", 10, "first", top], "past the other one");
    assert(Math.abs(now.s[3] - 2) <= 1, JSON.stringify(now.s));
    assert(now.start[0] < now.end[0], "the handles are the wrong way round");
  });

  await step(name("at the edge it scrolls and selects on, over pages"), async () => {
    await restart();
    const word = await place("first", 12);
    await holdFor(word);
    const edge = await page.evaluate(() => ((b) => [b.left + 60, Math.min(b.bottom, innerHeight) - 8])(app.getBoundingClientRect()));
    const from = await page.evaluate(() => knob("end"));
    await pull(from, edge, { rest: () => page.waitForFunction(() => app.scrollTop > app.querySelectorAll("[data-page]")[1].offsetTop + 60, null, { timeout: 20_000 }) });
    await wait(page, () => menu());
    const now = await seen();
    assert.deepEqual(now.s.slice(0, 2), ["first", 10]);
    assert((await page.evaluate((id) => ed.getBlockPage(id), now.s[2])) > 1, `selected to ${now.s[2]}`);
    // The handle may hang below what is seen: a little further, as anybody would.
    await page.evaluate(() => scrollDown(90));
    await wait(page, () => menu());
    Object.assign(now, await seen());
    const back = await page.evaluate(() => ((b) => [b.left + 60, b.top + 8])(app.getBoundingClientRect()));
    const height = now.top;
    await pull(now.end, back, { rest: () => page.waitForFunction((h) => app.scrollTop < h - 200, height, { timeout: 20_000 }) });
    assert(Number((await seen()).s[2].replace("line", "")) < Number(now.s[2].replace("line", "")), "it didn't come back");
  });

  await step(name("in a table the handles select cells, and text again in the first one"), async () => {
    await restart();
    await page.evaluate(async () => {
      await scrollDown(at("cell00", 2)[1] - app.getBoundingClientRect().top - 90);
    });
    const [first, other, same] = [await place("cell00", 2), await place("cell11", 1), await place("cell00", 8)];
    await holdFor(first);
    await pullTo("end", other);
    await wait(page, () => menu());
    let now = await seen();
    assert.deepEqual([now.cells, now.texts.map((t) => t.slice(0, 6))], [true, ["Cell00", "Cell01", "Cell10", "Cell11"]]);
    assert.deepEqual(now.menu, ["Cut", "Copy", "Paste", "More"]);
    await shot("cells");
    await press("more");
    const rows = () => page.evaluate(() => [...document.querySelectorAll(".cw-menu [role=menuitem]")].map((r) => [r.textContent.trim(), Math.round(r.getBoundingClientRect().height)]));
    await wait(page, () => document.querySelector(".cw-menu-touch"));
    const all = await rows();
    assert(all.every(([, h]) => h >= 44) && !all.some(([t]) => t.startsWith("Copy")) && all.some(([t]) => t.startsWith("Table")), JSON.stringify(all));
    await page.locator(".cw-menu [role=menuitem]", { hasText: /^Table/ }).first().tap();
    await wait(page, () => ((r) => r && r.top > 0 && r.bottom < innerHeight)(document.querySelector(".cw-menu-inside [role=menuitem]")?.getBoundingClientRect()));
    await shot("more");
    await closeMore();
    // Within the first cell again, that is text.
    await holdFor(first);
    assert((await seen()).cells, "held on cells that are selected, they stay so");
    await page.touchscreen.tap(...same);
    await holdFor(first);
    now = await seen();
    assert.deepEqual([now.cells, now.texts], [false, ["Cell00"]]);
  });

  await step(name("a picture, a header and a suggestion have what they need in the menu"), async () => {
    await restart();
    await page.evaluate(async () => {
      await scrollDown(at("line0", 1)[1] - app.getBoundingClientRect().top - app.clientHeight * 0.7);
    });
    const under = await place("line0", 1);
    let now = await holdFor([under[0] + 20, under[1] - 50]);
    assert.deepEqual([now.menu, now.start], [["Cut", "Copy", "Paste", "More"], null]);
    await press("more");
    await wait(page, () => [...document.querySelectorAll(".cw-menu-touch [role=menuitem]")].some((r) => /Alt/i.test(r.textContent)));
    await closeMore();
    await page.evaluate(() => scrollDown(-app.scrollTop));
    const inHeader = await page.evaluate(() => ((r) => [r.left + 60, r.top + 40])(app.querySelector("[data-page]").getBoundingClientRect()));
    await hold(inHeader);
    await page.locator(".cw-menu-touch [role=menuitem]", { hasText: "Edit Header" }).tap();
    now = await holdFor(inHeader);
    assert(["Cut", "Paste"].includes(now.menu[0]) && now.s, `in the header: ${JSON.stringify(now)}`);
    await restart({ mode: "suggest" });
    now = await holdFor(await place("first", 12));
    assert.deepEqual([now.texts, now.menu], [["shared"], ["Cut", "Copy", "Paste", "Comment"]]);
    assert(await page.evaluate(() => !document.querySelector(".cw-comment-chip")), "the button to comment is there twice");
    await press("comment");
    await wait(page, () => document.activeElement.tagName === "TEXTAREA");
  });

  await step(name("in a web component a finger selects as well"), async () => {
    await page.evaluate(async () => {
      wc.destroy();
      document.body.innerHTML = `<div id="host" style="position:fixed;inset:0"></div>`;
      const root = document.getElementById("host").attachShadow({ mode: "open" });
      root.innerHTML = `<div id="c" style="height:100%"></div>`;
      window.wc = new WordCanvas({ container: root.getElementById("c"), view: { zoom: 1 } });
      window.h = await wc.whenReady();
      root.prepend(...[...document.querySelectorAll("style")].map((s) => s.cloneNode(true)));
      window.ed = __cw.editor;
      window.app = root.querySelector(".cw-app");
      while (!document.querySelector(".cw-touch-menu") || !root.querySelector(".cw-tb")) await new Promise((r) => setTimeout(r, 20));
      await frames2();
    });
    const point = await page.evaluate(async () => {
      const { id } = h.getDocument().blocks.find((b) => b.kind === "paragraph" && /^\w{4}/.test(b.runs[0]?.text ?? ""));
      await scrollDown(at(id, 1)[1] - app.getBoundingClientRect().top - app.clientHeight / 2);
      return at(id, 1);
    });
    await fingers.press([point]);
    await wait(page, () => selected().texts[0]?.length > 2);
    await fingers.lift();
    await wait(page, () => menu()?.includes("Copy") && [...app.querySelectorAll(".cw-touch-handle")].filter((e) => e.getBoundingClientRect().width === 44).length === 2);
  });

  await step(name("a tap places the caret, a second one there offers to paste and select, a drag scrolls"), async () => {
    await restart();
    const [a, empty, b] = [await place("first", 3), await place("empty", 0), await place("second", 5)];
    await page.touchscreen.tap(...a);
    await wait(page, () => selected().s?.[0] === "first");
    assert.equal((await seen()).menu, null);
    await page.touchscreen.tap(empty[0] + 60, empty[1]);
    await wait(page, () => selected().s?.[0] === "empty");
    await hold([empty[0] + 60, empty[1]]);
    await wait(page, () => menu());
    assert.deepEqual((await seen()).menu, ["Paste", "Select all"], "held where nothing is");
    await page.touchscreen.tap(...b);
    await wait(page, () => selected().s?.[0] === "second");
    await page.waitForTimeout(600); // or the two are a double tap
    await page.touchscreen.tap(...b);
    await wait(page, () => menu());
    assert.deepEqual((await seen()).menu, ["Paste", "Select", "Select all"]);
    await shot("caret");
    await press("select");
    await wait(page, () => selected().texts[0] === "Tuesday" && knob("end") && menu()?.[0] === "Cut");
    // Moved before it was held.
    await page.touchscreen.tap(...a);
    await wait(page, () => selected().s?.[0] === "first");
    const { s, top } = await seen();
    await pull([a[0], b[1]], [a[0], b[1] - 120], { rest: () => page.waitForTimeout(560) });
    const now = await seen();
    assert.deepEqual([now.s, now.menu], [s, null]);
    if (engine === "chromium") assert(now.top > top + 50, "it didn't scroll");
    // While the page moves the menu is away.
    await page.evaluate(() => scrollDown(-app.scrollTop));
    await holdFor(a);
    // Asked while it scrolls: it is only away for a moment.
    const during = await page.evaluate(() => new Promise((done) => {
      app.addEventListener("scroll", () => done(menu()), { once: true });
      app.scrollTop += 20;
    }));
    assert.equal(during, null, "the menu stays while the page moves");
    await wait(page, () => menu());
    // Also when it is a finger that moves it.
    const [x, y] = await page.evaluate(() => ((b) => [b.left + app.clientWidth * 0.8, b.top + app.clientHeight * 0.6])(app.getBoundingClientRect()));
    await fingers.press([[x, y]]);
    await wait(page, () => !menu());
    for (let i = 1; i <= 5; i++) await fingers.move([[x, y - 6 * i]]);
    assert.equal((await seen()).menu, null);
    await fingers.lift();
    await wait(page, () => menu()?.[0] === "Cut" && selected().texts.length);
    // A real keyboard, such as a tablet's, goes to what is selected, and then it is as with a mouse.
    await page.evaluate(() => document.activeElement?.blur());
    await page.keyboard.press("Shift+ArrowRight");
    await wait(page, () => !menu() && !knob("end") && document.activeElement.getAttribute("aria-label") === "Document editor");
    // The first letter counts already.
    const start = () => page.evaluate(() => h.getDocument().blocks.find((b) => b.id === "second").runs.map((r) => r.text).join("").slice(0, 14));
    const word = await page.evaluate(() => at("second", 5));
    await page.evaluate(() => document.activeElement?.blur());
    await holdFor(word);
    await page.keyboard.type("hello");
    await wait(page, () => selected().s?.[3] === 8);
    assert.equal(await start(), "On hello we wa");
    // Also after a tap on the bar, and in the list behind "...".
    for (const bold of ["bar", "more"]) {
      await restart({ touch: { bar: { opens: "writing" } } });
      await page.evaluate(() => document.activeElement?.blur());
      await holdFor(await place("second", 5));
      if (bold === "bar") await page.locator(".cw-tb [aria-label=Bold]").tap();
      else await press("more"), await page.locator(".cw-menu-touch [role=menuitem]", { hasText: /^Bold/ }).tap();
      await wait(page, () => h.getDocument().blocks.find((b) => b.id === "second").runs.some((r) => r.text === "Tuesday" && r.style.bold));
      await page.keyboard.type("hello");
      await wait(page, () => selected().s?.[3] === 8);
      assert.equal(await start(), "On hello we wa", bold);
    }
    // After a tap beside the editor they are for what is there.
    await holdFor(word);
    await page.evaluate(() => {
      document.activeElement?.blur();
      document.body.insertAdjacentHTML("beforeend", `<p id="beside" style="position:fixed;z-index:9;left:0;bottom:0;width:80px;height:44px;margin:0">Beside</p>`);
    });
    await page.locator("#beside").tap();
    await page.keyboard.type("xy");
    await page.evaluate(() => frames2());
    assert.equal(await start(), "On hello we wa", "keys for the page around it changed the text");
  });

  await step(name("what somebody else writes meanwhile moves what stays selected along"), async () => {
    await restart();
    const [word, [x, y]] = [await place("first", 12), await place("first", 72)];
    await holdFor(word);
    const from = (await seen()).end;
    await fingers.press([from]);
    await page.evaluate(() => {
      const next = structuredClone(h.getDocument());
      const run = next.blocks[0].runs[0];
      run.text = `Hello ${run.text}`;
      ed.applyRemote(next, [{ type: "insertText", at: { blockId: "first", offset: 0 }, text: "Hello " }]);
    });
    for (let i = 1; i <= 4; i++) await fingers.move([[from[0] + ((x - from[0]) * i) / 4, from[1] + ((y + 18 - from[1]) * i) / 4]]); // the handle hangs below its line
    await fingers.lift();
    await wait(page, () => menu());
    const { s, texts } = await seen();
    assert.equal(s[1], 16);
    assert(texts[0].startsWith("shared"), texts[0]);
  });

  await step(name("copy, cut and paste, and a word where the browser doesn't let us"), async () => {
    await restart();
    if (engine !== "chromium") {
      // Playwright's WebKit has no clipboard for a page: this stands in for it, with the rule of an iPhone.
      await page.evaluate(() => {
        let kept = [];
        const may = () => navigator.userActivation?.isActive !== false;
        const clipboard = {
          write: async (items) => void (kept = may() ? items : kept),
          read: async () => (may() ? kept : Promise.reject(new DOMException("no", "NotAllowedError"))),
          readText: async () => Promise.reject(new DOMException("no", "NotAllowedError")),
        };
        Object.defineProperty(navigator, "clipboard", { value: clipboard, configurable: true });
        document.execCommand = () => false;
      });
    }
    const [word, end] = [await place("first", 12), await place("empty", 0)];
    const text = () => page.evaluate(() => h.getDocument().blocks.slice(0, 3).map((b) => b.runs.map((r) => r.text).join("")));
    await holdFor(word);
    await press("copy");
    await wait(page, () => !menu());
    assert.deepEqual((await seen()).texts, ["shared"], "what was copied isn't selected any more");
    await hold([end[0] + 40, end[1]]);
    await wait(page, () => menu()?.[0] === "Paste");
    await press("paste");
    await wait(page, () => h.getDocument().blocks[1].runs.map((r) => r.text).join("") === "shared");
    await holdFor(word);
    await press("cut");
    await wait(page, () => !h.getDocument().blocks[0].runs.map((r) => r.text).join("").includes("shared"));
    await page.evaluate(() => {
      const no = async () => { throw new DOMException("no", "NotAllowedError"); };
      window.asked = 0;
      Object.defineProperty(navigator, "clipboard", { value: { read: () => (asked++, no()), readText: () => (asked++, no()), write: no, writeText: no }, configurable: true });
      document.execCommand = () => false;
    });
    const before = await text();
    await holdFor(await place("second", 5));
    await press("paste");
    await page.getByText("The browser didn't let us paste.").first().waitFor();
    assert.deepEqual([await text(), await page.evaluate(() => asked)], [before, 1], "it was asked more than once, or text went");
    await holdFor(await place("second", 5));
    await press("cut");
    await page.getByText("The browser didn't let us copy, so nothing was cut.").first().waitFor();
    assert.deepEqual([await text(), (await seen()).texts], [before, ["Tuesday"]], "text went that isn't on the clipboard");
    // While the clipboard takes its time somebody writes, elsewhere and then in the word.
    const cutWhile = async (blockId) => {
      await page.evaluate(() => navigator.clipboard.write = () => new Promise((done) => (window.copied = done)));
      await press("cut");
      await wait(page, () => window.copied);
      await page.evaluate((blockId) => {
        const next = structuredClone(h.getDocument());
        const at = { blockId, offset: blockId === "second" ? 6 : 0 };
        const { runs } = next.blocks.find((b) => b.id === blockId);
        runs[0].text = runs[0].text.slice(0, at.offset) + "Q" + runs[0].text.slice(at.offset);
        ed.applyRemote(next, [{ type: "insertText", at, text: "Q" }]);
        copied();
        window.copied = null;
      }, blockId);
    };
    await restart(); // without the messages, which are over the text
    await holdFor(await place("second", 5));
    await cutWhile("second");
    await page.getByText("The text was copied, but not cut").first().waitFor();
    assert((await text()).join().includes("TueQsday"), JSON.stringify(await text()));
    await restart();
    await holdFor(await place("first", 12));
    await cutWhile("line80");
    await wait(page, () => h.getDocument().blocks[0].runs.map((r) => r.text).join("").startsWith("Rooms are  by two"));
  });

  await step(name("who only reads can copy and search"), async () => {
    await restart({ readonly: true });
    const now = await holdFor(await place("first", 12));
    assert.deepEqual([now.texts, now.menu], [["shared"], ["Copy", "Find"]]);
    await press("find");
    await wait(page, () => [...document.querySelectorAll("input")].some((i) => i.getAttribute("aria-label") === "Find" && i.value === "shared" && i.offsetParent));
  });

  await step(name("a host can leave it out, choose what the menu has, and add to it"), async () => {
    await restart({ touch: { selection: false } });
    await hold(await place("first", 12));
    assert.deepEqual((({ texts, menu, start }) => [texts, menu, start])(await seen()), [[], null, null]);
    // Functions can't be handed over from outside the page.
    await page.evaluate(() => {
      const Plain = (window.WC = WordCanvas);
      const own = (id, label) => ({ id, label, onClick: (editor) => (window.asked = [id, typeof editor.getSelection]) });
      window.WordCanvas = class extends Plain {
        constructor(o) {
          super({ ...o, ...(o.own === "menu" ? { touch: { menu: ["copy", own("own.ask", "Ask"), "find"] } } : o.own === "long" ? { touch: { menu: ["copy", ...["Ask", "Translate", "Send"].map((w) => own("own." + w, w + " this to all of the colleagues in the office"))] } } : { floatingToolbar: { buttons: ["bold", own("own.one", "First of ours"), own("comment", "Second of ours")] } }) });
        }
      };
    });
    await restart({ own: "bar" });
    // Those of the bar that isn't there for a finger. Where there is no room, they are behind "...".
    const { menu: all } = await holdFor(await place("first", 12));
    assert.equal(all.at(-1), "More");
    if (!all.includes("Second of ours")) {
      await press("more");
      await page.locator(".cw-menu-touch [role=menuitem]", { hasText: "Second of ours" }).tap();
    } else await page.locator(".cw-touch-menu button", { hasText: "Second of ours" }).tap();
    assert.deepEqual(await page.evaluate(() => asked), ["comment", "function"], "it has the name of one of ours");
    await restart({ own: "menu" });
    const now = await holdFor(await place("first", 12));
    assert.deepEqual(now.menu, ["Copy", "Ask", "Find"]);
    await press("own\\.ask");
    assert.deepEqual(await page.evaluate(() => asked), ["own.ask", "function"]);
    if (at.endsWith("phone")) {
      // What has no room is behind "...", and nothing that the host didn't choose.
      await restart({ own: "long" });
      const { menu: some } = await holdFor(await place("first", 12));
      assert.equal(some.at(-1), "More");
      await press("more");
      const rows = await page.locator(".cw-menu-touch [role=menuitem]").allTextContents();
      assert(rows.length > 0 && rows.every((t) => t.includes("colleagues")), JSON.stringify(rows));
      await closeMore();
    }
    await page.evaluate(() => (window.WordCanvas = window.WC));
    await restart({ touch: { menu: false } });
    await hold(await place("first", 12));
    await wait(page, () => knob("end") && [...document.querySelectorAll(".cw-fmtbar")].some((b) => getComputedStyle(b).display !== "none"));
    assert.equal((await seen()).menu, null);
  });

  await page.evaluate(() => wc.destroy());
  assert.equal(await page.evaluate(() => document.querySelectorAll(".cw-touch-menu, .cw-touch-handle").length), 0, "something stayed behind");
}

/** A laptop with a touch screen: its mouse is the main way to point, so nothing is different. */
export async function checkLaptop(browser, origin, step, fingersOf) {
  const page = await browser.newPage({ viewport: { width: 1366, height: 768 } });
  await page.goto(origin);
  await page.waitForFunction(() => window.WordCanvas);
  await step("laptop with a touch screen: a finger does what it did, and so does the mouse", async () => {
    assert(await page.evaluate(() => "ontouchstart" in window && matchMedia("(pointer: fine)").matches && matchMedia("(any-pointer: coarse)").matches), "this isn't such a laptop");
    await page.evaluate(mountText);
    const [x, y] = await page.evaluate(() => at("first", 12));
    const fingers = await fingersOf(page, true);
    for (const rest of [700, 0]) {
      await fingers.press([[x, y]]);
      await page.waitForTimeout(rest);
      await fingers.lift();
      await page.waitForTimeout(600); // or the next one is the second of two
    }
    await page.waitForFunction(() => selected().s?.[0] === "first");
    assert.deepEqual(await page.evaluate(() => selected().texts), []);
    assert.equal(await page.evaluate(() => !!document.querySelector(".cw-touch-menu, .cw-touch-handle")), false);
    await page.keyboard.press("Escape");
    await page.mouse.dblclick(x, y);
    await page.waitForFunction(() => [...document.querySelectorAll(".cw-fmtbar")].some((b) => getComputedStyle(b).display !== "none"));
    assert.equal(await page.evaluate(() => document.querySelectorAll(".cw-touch-menu, .cw-touch-handle").length), 0);
    await page.mouse.click(x, y, { button: "right" });
    await page.waitForFunction(() => document.querySelector(".cw-menu"));
    assert(await page.evaluate(() => !document.querySelector(".cw-menu-touch") && document.querySelector(".cw-menu [role=menuitem]").getBoundingClientRect().height < 34));
  });
}
