// The view follows what the user does by keyboard, and stays where it is for everything else:
// in a box of its own, in a page that scrolls as well, and where only the host scrolls.
import assert from "node:assert/strict";

const HOSTS = {
  "a fixed box": `<div id="c" style="height:600px"></div>`,
  "a box taller than the window": `<div style="height:300px">Header</div><div id="c" style="height:1500px"></div><div style="height:900px"></div>`,
  "a host that scrolls": `<div style="height:60px">Bar</div><div style="height:640px;overflow:auto"><div style="height:200px">Intro</div><div id="c"></div></div><div style="height:900px"></div>`,
};

/** `pictures`: a document of tall shapes with two lines of text, instead of one of text. */
const mount = async (page, html, pictures = false) => {
  await page.evaluate(async ([hostHtml, isTall]) => {
    document.body.innerHTML = hostHtml;
    const component = document.querySelector("[data-component]");
    if (component) component.attachShadow({ mode: "open" }).innerHTML = `<div style="height:640px;overflow:auto"><slot></slot></div>`;
    window.c = new WordCanvas({ container: document.getElementById("c") });
    window.h = await c.whenReady();
    const doc = h.getDocument();
    const p = doc.blocks.find((b) => b.kind === "paragraph" && b.runs.length);
    const P = (id, text) => ({ ...p, id, runs: [{ ...p.runs[0], text }] });
    const blocks = Array.from({ length: 120 }, (_, i) => P(`p${i}`, `Paragraph ${i} with some words in it to walk along.`));
    blocks[100] = P("p100", "The only heron in this text.");
    blocks[1] = { ...blocks[1], runs: [...blocks[1].runs, { text: "1", style: { ...p.runs[0].style, footnoteRef: "n1" } }] };
    const cell = (r, c) => ({ id: `t${r}-${c}`, colSpan: 1, blocks: [P(`t${r}x${c}`, `cell ${r} ${c}`)] });
    blocks.splice(60, 0, { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: Array.from({ length: 30 }, (_, r) => ({ cells: [cell(r, 0), cell(r, 1)] })) });
    blocks.splice(3, 0, { kind: "shape", id: "box", revision: 0, geometry: { preset: "rect" }, widthPx: 300, heightPx: 80, align: "left", text: { blocks: [P("inbox", "In the box")] } });
    const tall = (id) => ({ kind: "shape", id, revision: 0, geometry: { preset: "rect" }, widthPx: 300, heightPx: 850, align: "left" });
    if (isTall) await c.setDocument({ ...doc, blocks: [P("first", "Before"), tall("s1"), tall("s2"), P("middle", "Between"), tall("s3"), tall("s4")] });
    else await c.setDocument({ ...doc, section: { ...doc.section, header: [P("head", "The header")] }, footnotes: { n1: [P("note", "The note")] }, blocks });
    window.scrollers = () => {
      const out = [];
      for (let e = document.querySelector("#c .cw-app"); e; e = e.assignedSlot ?? e.parentElement ?? e.getRootNode().host) if (e === document.scrollingElement || /auto|scroll/.test(getComputedStyle(e).overflowY)) out.push(e);
      return out;
    };
    // Where the field for typing is, which is where the caret is.
    window.where = () => {
      const r = document.querySelector('#c [aria-label="Document editor"]').getBoundingClientRect();
      const v = visualViewport;
      let [top, bottom] = [v.offsetTop, v.offsetTop + v.height];
      for (const e of scrollers().filter((s) => s !== document.scrollingElement)) {
        const b = e.getBoundingClientRect();
        [top, bottom] = [Math.max(top, b.top), Math.min(bottom, b.bottom)];
      }
      const { blockId, offset } = h.getSelection()?.focus ?? {};
      return { isSeen: r.top >= top - 1 && r.bottom <= bottom + 1, above: Math.round(r.top - top), below: Math.round(bottom - r.bottom), scrolled: scrollers().map((e) => Math.round(e.scrollTop)).join(), at: `${blockId}:${offset}` };
    };
  }, [html, pictures]);
  await page.waitForFunction(() => [...document.querySelectorAll("#c canvas")].some((k) => k.getBoundingClientRect().width > 500 && k.getBoundingClientRect().height > 500));
  await page.waitForTimeout(300);
};

export async function checkCaretInView(page, step) {
  const where = async () => (await page.waitForTimeout(60), page.evaluate(() => where()));
  const seen = async (what) => {
    const w = await where();
    assert(w.isSeen, `${what}: the caret is out of view, ${JSON.stringify(w)}`);
    return w;
  };
  /** Somewhere in the page's canvas, `y` below its top. */
  const pointAt = (y, x = 0.5) =>
    page.evaluate(([dy, fx]) => {
      const r = [...document.querySelectorAll("#c canvas")].map((k) => k.getBoundingClientRect()).find((k) => k.width > 500 && k.height > 500);
      return [r.x + r.width * fx, r.y + dy];
    }, [y, x]);
  const toTop = async () => {
    await page.evaluate(() => scrollers().forEach((e) => (e.scrollTop = 0)));
    await page.waitForTimeout(150); // the first page is painted again
  };
  /** Scrolls the caret out of view, as with the wheel. */
  const away = async () => {
    await page.evaluate(() => {
      const e = scrollers().find((s) => s.scrollHeight > s.clientHeight + 2000);
      e.scrollTop = e.scrollTop > 3000 ? 0 : 6000;
    });
    assert.equal((await where()).isSeen, false, "the caret should be out of view now");
  };

  for (const [name, html] of Object.entries(HOSTS)) await step(`the view follows the caret in ${name}, and nothing else`, async () => {
    await mount(page, html);
    await page.mouse.click(...(await pointAt(130)));
    await seen("a click");
    for (const [key, times] of [["Control+End", 1], ["Control+Home", 1], ["ArrowDown", 40], ["ArrowUp", 40], ["Control+Shift+End", 1], ["Control+Home", 1], ["Shift+ArrowDown", 40], ["ArrowRight", 1], ["Enter", 40]]) {
      for (let i = 0; i < times; i++) await page.keyboard.press(key);
      await seen(`${times} x ${key}`);
    }
    for (const key of ["x", "Backspace", "ArrowRight", "ArrowLeft", "ArrowDown", "Home", "End", "Shift+ArrowLeft", "Backspace", "Enter", "Control+z", "Control+y", "Delete", "Control+ArrowLeft"]) {
      await away();
      await page.keyboard.press(key);
      const w = await seen(`${key} after scrolling away`);
      assert(Math.min(w.above, w.below) >= 8, `${key}: no room beside the caret, ${JSON.stringify(w)}`);
    }

    // A page down moves the caret by about what is seen, and a page up back again.
    await page.keyboard.press("Control+Home");
    const pages = [await where()];
    for (const key of ["PageDown", "PageDown", "PageDown", "PageUp", "PageUp", "PageUp", "PageUp"]) {
      await page.keyboard.press(key);
      pages.push(await seen(key));
    }
    assert.equal(new Set(pages.slice(0, 4).map((w) => w.at)).size, 4, "each Page Down goes on");
    assert.equal(pages[7].at, pages[0].at, "one more back leads to the start"); // less is seen above the box
    await page.keyboard.press("Shift+PageDown");
    assert.notDeepEqual(...(await page.evaluate(() => [h.getSelection().anchor, h.getSelection().focus])));
    let [last, now] = ["", (await where()).at];
    for (let i = 0; i < 150 && now !== last; i++) {
      last = now;
      await page.keyboard.press("PageDown");
      // Where little is seen at once, the end of a page can take one press of its own.
      if (!(await where()).isSeen) await page.keyboard.press("PageDown");
      now = (await seen(`Page Down from ${last}`)).at;
    }
    await page.keyboard.press("Control+End");
    assert.equal((await where()).at, now, "Page Down reaches the end");

    // What the user sees already doesn't move: typing, a click near the edge, the wheel.
    await page.keyboard.press("Control+Home");
    for (let i = 0; i < 6; i++) await page.keyboard.press("ArrowDown");
    const still = await where();
    await page.keyboard.type("some words");
    assert.equal((await where()).scrolled, still.scrolled, "typing in view scrolls");
    await page.evaluate(() => (scrollers().find((s) => s.scrollHeight > s.clientHeight + 2000).scrollTop += 137));
    const before = await where();
    const [x] = await pointAt(0);
    const y = await page.evaluate(() => Math.max(...scrollers().filter((e) => e !== document.scrollingElement).map((e) => e.getBoundingClientRect().top), 0) + 6);
    await page.mouse.click(x, y);
    assert.equal((await where()).scrolled, before.scrolled, "a click scrolls");

    // Other ways to somewhere: the next match, the next cell.
    const find = async (words) => {
      await toTop();
      await page.keyboard.press("Control+f");
      await page.getByPlaceholder("Find", { exact: true }).fill(words);
      await page.keyboard.press("Enter");
      await page.keyboard.press("Escape");
      return (await seen(`Find ${words}`)).at;
    };
    assert.match(await find("heron"), /^p100:/);
    assert.match(await find("cell 0 0"), /^t0x0:/);
    for (let i = 0; i < 40; i++) await page.keyboard.press("Tab");
    assert.match((await seen("Tab through a table")).at, /^t20x0:/);
    assert.match(await find("cell 29 1"), /^t29x1:/);
    for (const words of ["one", "two"]) {
      await page.keyboard.press("Tab");
      await page.keyboard.type(words);
    }
    await seen("Tab in the last cell");
    const added = await page.evaluate(() => h.getDocument().blocks.find((b) => b.id === "t").rows.slice(30).map((r) => r.cells.map((x) => x.blocks[0].runs.map((y) => y.text).join(""))));
    assert.deepEqual(added, [["one", "two"]], "Tab in the last cell makes one row and fills it from its start");

    // In a header, a note and a text box, and out of them.
    await toTop();
    await page.mouse.dblclick(...(await pointAt(50, 0.2)));
    assert.match((await where()).at, /^head:/);
    await away();
    await page.keyboard.type("x");
    await seen("typing in a header");
    await away();
    await page.keyboard.press("Escape");
    await seen("leaving a header");
    assert.match(await find("The note"), /^note:/);
    await away();
    await page.keyboard.type("x");
    assert.match((await seen("typing in a note")).at, /^note:/);
    await page.keyboard.press("PageDown");
    assert.match((await seen("Page Down out of a note")).at, /^p[1-9]\d?:/);
    assert.match(await find("In the box"), /^inbox:/);
    await away();
    await page.keyboard.type("x");
    assert.match((await seen("typing in a text box")).at, /^inbox:/);
    await page.evaluate(() => c.destroy());
  });

  await step("Page Down and Page Up pass over no picture, however tall", async () => {
    await mount(page, HOSTS["a fixed box"], true);
    await page.mouse.click(...(await pointAt(110)));
    await page.keyboard.press("Control+Home");
    const walk = async (key, sign) => {
      const [at, tops] = [new Set(), []];
      const room = await page.evaluate(() => scrollers()[0].clientHeight);
      for (let i = 0; i < 60; i++) {
        const { at: caret } = await where();
        const top = await page.evaluate(() => scrollers()[0].scrollTop);
        at.add(caret.split(":")[0]);
        if (i > 0) assert((top - tops.at(-1)) * sign <= room, `${key} went from ${tops.at(-1)} to ${top}`);
        if (tops.length > 2 && top === tops.at(-1) && top === tops.at(-2)) break;
        assert(i === 0 || (top - tops.at(-1)) * sign >= 0, `${key} went back from ${tops.at(-1)} to ${top}`);
        tops.push(top);
        await page.keyboard.press(key);
      }
      return { at: [...at], from: tops[0], to: tops.at(-1) };
    };
    const down = await walk("PageDown", 1);
    assert.deepEqual(down.at, ["first", "middle"]);
    const end = await page.evaluate(() => scrollers()[0].scrollHeight - scrollers()[0].clientHeight);
    assert(down.to > end - 200, `stopped at ${down.to} of ${end}`);
    const up = await walk("PageUp", -1);
    assert.deepEqual(up.at, ["middle", "first"]);
    assert(up.to < 120, `stopped at ${up.to}`);
    await page.evaluate(() => c.destroy());
  });

  await step("a web component that scrolls around the editor is scrolled, not the page", async () => {
    await mount(page, `<div data-component><div id="c"></div></div><div style="height:2000px"></div>`);
    await page.mouse.click(...(await pointAt(130)));
    for (const key of ["Control+End", "PageUp", "Control+Home", "PageDown"]) {
      await page.keyboard.press(key);
      await seen(key);
      assert.equal(await page.evaluate(() => scrollY), 0, `${key} scrolls the page`);
    }
    await page.evaluate(() => c.destroy());
  });

  await step("a phone's keyboard doesn't cover the caret, nor the end of the document", async () => {
    await page.addInitScript(() => {
      const v = Object.assign(new EventTarget(), { offsetLeft: 0, offsetTop: 0, get pageLeft() { return scrollX; }, get pageTop() { return scrollY; }, scale: 1, get width() { return innerWidth; }, height: 0 });
      Object.defineProperty(window, "visualViewport", { value: v });
      window.keyboard = (height) => {
        v.height = innerHeight - height;
        v.dispatchEvent(new Event("resize"));
      };
      v.height = innerHeight;
    });
    await page.reload();
    await page.waitForFunction(() => window.loaded);
    await mount(page, `<div id="c" style="height:100vh"></div>`);
    await page.mouse.click(...(await pointAt(130)));
    await page.keyboard.press("Control+End");
    await page.evaluate(() => keyboard(400));
    await seen("the keyboard opens");
    await page.keyboard.type("x");
    const w = await seen("typing above the keyboard");
    assert(w.below >= 8, JSON.stringify(w));
    await away();
    const { scrolled } = await where();
    await page.evaluate(() => keyboard(0));
    await page.evaluate(() => keyboard(400));
    assert.equal((await where()).scrolled, scrolled, "it opens while the user reads elsewhere");
    await page.evaluate(() => keyboard(0));
    assert.equal(await page.evaluate(() => document.querySelector("#c .cw-app").style.paddingBottom), "", "no room is left behind");
    await page.evaluate(() => c.destroy());
  });
}
